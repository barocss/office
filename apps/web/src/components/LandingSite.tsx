import {useState} from "react";
import {
    ArrowRight,
    ArrowUpRight,
    Check,
    Copy,
    FileSpreadsheet,
    FileText,
    Presentation,
    Terminal,
    Workflow,
} from "lucide-react";

type EditorKind = "doc" | "sheet" | "slide" | "board";
type PreviewTab = "sync" | EditorKind;

interface LandingSiteProps {
    onLaunchEditor: (kind: EditorKind) => void;
}

const CODE_TABS: Array<{id: string; label: string; code: string}> = [
    {
        id: "mcp",
        label: "MCP",
        code: `// .mcp.json — Claude Code · Codex · Cursor 연동
{
  "mcpServers": {
    "barocss-office": {
      "command": "npx",
      "args": ["-y", "@barocss/office-sdk", "mcp", "--file", "./workspace.json"]
    }
  }
}`,
    },
    {
        id: "sdk",
        label: "Node.js SDK",
        code: `import { Workspace } from "@barocss/office-core";
import { createOffice } from "@barocss/office-sdk";

const ws = new Workspace({ actor: "ai_agent" });
const office = createOffice(ws);

const sheet = office.sheet("sheet-q4-rev");
sheet.defineNamedRange("Q4_REV", "B2:B4");
sheet.range("D2:D4").setValidation({
  type: "list",
  options: ["초과 달성", "진행 중", "미달"],
});
sheet.setCell("B2", 58_000_000);

const total = sheet.evaluateCell("B5"); // 155_000_000
office.syncBindings();`,
    },
    {
        id: "worktree",
        label: "Worktree PR",
        code: `import { createOfficeWorktree } from "@barocss/office-sdk";

// 원본 문서를 건드리지 않고 Docs · Sheets · Slides를 격리 분기
const wt = createOfficeWorktree(ws, { title: "Q4 실적 반영" });
wt.sdk.sheet("sheet-q4-rev").setCell("B2", 58_000_000);
wt.sdk.syncBindings();
wt.sdk.slide("slide-exec").autoFixLayout();

// Lint + 3-Way 충돌 검사 통과 시에만 안전하게 머지
const diff = wt.diff();
wt.merge();`,
    },
    {
        id: "plugin",
        label: "Plugin API",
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
        ? [{ unitId, kind, severity: "error", code: "SECRET_LEAK", message: "민감 키 포함", location: "doc" }]
        : [],
  ],
});`,
    },
    {
        id: "binding",
        label: "Live Binding",
        code: `# Sheets (Single Source of Truth)
sheet-q4-rev!B5  =SUM(B2:B4)  ->  ₩145,000,000

# Docs (인라인 바인딩 칩으로 자동 렌더링)
실시간 Q4 총 매출: {{sheet-q4-rev!B5:currency => ₩145,000,000}}

# Slides (KPI 카드 · 헤드리스 SVG 프리뷰 자동 동기화)
{{sheet-q4-rev!B5:currency}} / Q4 목표 초과 달성`,
    },
];

const PACKAGES = [
    {name: "@barocss/office-sdk", desc: "Isomorphic SDK, Worktree, Plugin API, Live Binding, Linter, SVG Preview & Stdio MCP"},
    {name: "@barocss/office-core", desc: "Unified Workspace, DocUnit, SheetUnit & CRDT Sync Providers"},
    {name: "@barocss/office-schemas", desc: "Deterministic doc-sync CRDT Schemas for Docs, Sheets & Slides"},
    {name: "@barocss/office-doc", desc: "Native DOM Word Engine, A4 Pagination, Track Changes & DOCX"},
    {name: "@barocss/office-sheet", desc: "Safe AST Formula Engine (33+ fns), Cross-Sheet Refs, Validation, Pivot & XLSX"},
    {name: "@barocss/office-slide", desc: "Absolute-Coordinate Canvas Model, Smart Connectors, Charts, Tables & PPTX"},
    {name: "@barocss/office-ai-harness", desc: "AI Proposal Diff Preview, Human Undo Isolation & LLM Tool Loop"},
];

const EDITOR_SPECS: Array<{
    id: EditorKind;
    index: string;
    name: string;
    engine: string;
    summary: string;
    points: string[];
}> = [
    {
        id: "doc",
        index: "01",
        name: "Docs",
        engine: "Native DOM · A4 Pagination",
        summary: "ProseMirror와 contenteditable 없이 doc-sync CRDT 위에 직접 구현한 워드 엔진.",
        points: [
            "블록 거터 핸들(+ / ⋮⋮) 및 드래그 순서 재정렬",
            "Track Changes 건별 수락/거절 · 인라인 링크 팝오버",
            "표 엣지 빠른 행/열 추가 · 코드 복사 헤더 · DOCX 입출력",
        ],
    },
    {
        id: "sheet",
        index: "02",
        name: "Sheets & Bases",
        engine: "Canvas 2D · Safe AST Formula",
        summary: "eval() 없는 안전 AST 수식 엔진과 실시간 그리드↔칸반 뷰를 결합한 스프레드시트.",
        points: [
            "클릭/드래그 수식 빌더 · Named Ranges · 6색 참조 박스",
            "Bases 실시간 그리드↔칸반 뷰 · 드롭다운/체크박스 유효성 검사",
            "다중 시트 교차 수식 · SPARKLINE() · 피벗 요약 · XLSX",
        ],
    },
    {
        id: "slide",
        index: "03",
        name: "Slides",
        engine: "Design Canvas · SVG & PPTX",
        summary: "1280×720 절대좌표 디자인 캔버스, 자석 연결선, 발표자 모드를 제공하는 프레젠테이션.",
        points: [
            "네이티브 인라인 편집 표(table) · 실시간 SVG 차트(막대/선/도넛)",
            "등간격 거리 가이드(px) · 실시간 좌표/크기/각도 HUD",
            "발표자 노트/다음 슬라이드 미리보기 · Docs→Deck 생성 · PPTX",
        ],
    },
    {
        id: "board",
        index: "04",
        name: "Boards",
        engine: "Infinite Dot-Grid · Mindmap",
        summary: "단일 CRDT 모델 위에서 동작하는 무한 캔버스 화이트보드와 마인드맵.",
        points: [
            "무한 팬/줌 도트 그리드 · 빈 공간 더블클릭 즉시 스티커 생성",
            "충돌 회피 하위 노드 분기 · 실시간 자석 베지어 곡선 연결선",
            "실시간 협업 · Undo/Redo · 헤드리스 SVG 스냅샷 완벽 연동",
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

export default function LandingSite({onLaunchEditor}: LandingSiteProps) {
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

    const currentTab = CODE_TABS.find(t => t.id === activeCodeTab) ?? CODE_TABS[0];
    const activeEditorSpec = previewTab === "sync" ? null : EDITOR_SPECS.find(e => e.id === previewTab) ?? null;

    return (
        <div className="site-shell">
            {/* Minimal Swiss-Clean Top Navigation */}
            <header className="site-nav">
                <div className="site-nav-inner">
                    <a href="#top" className="site-brand">
                        <BrandMark />
                        <span className="site-brand-name">BaroCSS Office</span>
                        <span className="site-version-pill">0.4.0</span>
                    </a>
                    <nav className="site-nav-links" aria-label="사이트 탐색">
                        <a href="#editors">에디터</a>
                        <a href="#harness">AI Harness</a>
                        <a href="#compare">아키텍처</a>
                        <a href="#packages">패키지</a>
                        <a href="https://github.com/barocss/office" target="_blank" rel="noreferrer">
                            GitHub <ArrowUpRight size={12} />
                        </a>
                    </nav>
                    <div className="site-nav-actions">
                        <button type="button" className="site-btn-ghost" onClick={() => onLaunchEditor("sheet")}>
                            Sheets
                        </button>
                        <button type="button" className="site-btn-primary" onClick={() => onLaunchEditor("doc")}>
                            에디터 열기
                        </button>
                    </div>
                </div>
            </header>

            <main id="top" className="site-main">
                {/* Centered Editorial Hero — Zero Gradients */}
                <section className="site-hero">
                    <div className="site-eyebrow">Open-Source CRDT Office Harness · MIT</div>
                    <h1 className="site-hero-title">
                        사람과 AI 에이전트를 위한
                        <br />
                        오픈소스 CRDT 오피스
                    </h1>
                    <p className="site-hero-sub">
                        Docs, Sheets, Slides, Boards를 단일 <code>@barocss/doc-sync</code> CRDT 위에 통합했습니다.
                        Git식 Worktree 분기, 플러그인 훅, 23개 MCP 도구로 Claude Code·Codex·Cursor와 바로 연결됩니다.
                    </p>

                    <div className="site-hero-ctas">
                        <button type="button" className="site-cta-main" onClick={() => onLaunchEditor("doc")}>
                            라이브 에디터 열기 <ArrowRight size={15} />
                        </button>
                        <button type="button" className="site-cta-sec" onClick={() => onLaunchEditor("sheet")}>
                            Sheets &amp; Bases
                        </button>
                        <button type="button" className="site-cta-sec" onClick={() => onLaunchEditor("slide")}>
                            Slides
                        </button>
                        <button type="button" className="site-cta-sec" onClick={() => onLaunchEditor("board")}>
                            Boards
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
                            {copiedId === "hero-cli" ? <><Check size={12} /> 복사됨</> : <><Copy size={12} /> 복사</>}
                        </button>
                    </div>
                </section>

                {/* Full-Width Architectural Product Workbench Frame */}
                <section className="site-workbench" aria-label="실시간 크로스 유닛 인터랙티브 프리뷰">
                    <div className="site-wb-bar" role="tablist">
                        <div className="site-wb-tabs">
                            <button
                                type="button"
                                role="tab"
                                aria-selected={previewTab === "sync"}
                                className={`site-wb-tab ${previewTab === "sync" ? "active" : ""}`}
                                onClick={() => setPreviewTab("sync")}
                            >
                                Live Sync
                            </button>
                            <button
                                type="button"
                                role="tab"
                                aria-selected={previewTab === "doc"}
                                className={`site-wb-tab ${previewTab === "doc" ? "active" : ""}`}
                                onClick={() => setPreviewTab("doc")}
                            >
                                Docs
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
                        </div>
                        <button
                            type="button"
                            className="site-wb-launch"
                            onClick={() => onLaunchEditor(previewTab === "sync" ? "sheet" : previewTab)}
                        >
                            {previewTab === "sync" ? "Sheets에서 직접 열기" : `${activeEditorSpec?.name ?? ""} 열기`}
                            <ArrowUpRight size={13} />
                        </button>
                    </div>

                    {previewTab === "sync" ? (
                        <div className="site-wb-sync">
                            <div className="site-sync-slider-row">
                                <div className="site-sync-slider-meta">
                                    <span className="site-mono-tag">SOURCE CELL</span>
                                    <strong>sheet-q4-rev!B2</strong>
                                    <span className="site-muted">Docs Word Engine Q4 매출</span>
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
                                    aria-label="Docs 매출 시뮬레이션 슬라이더"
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
                                            <span>제품군</span>
                                            <span>Q4 매출</span>
                                            <span>상태</span>
                                        </div>
                                        <div className="site-sheet-row active">
                                            <span>Docs Word</span>
                                            <span>₩{(demoDocsRev / 1_000_000).toFixed(0)}M</span>
                                            <span>{demoDocsRev >= 40_000_000 ? "초과 달성" : "진행 중"}</span>
                                        </div>
                                        <div className="site-sheet-row">
                                            <span>Sheets Canvas</span>
                                            <span>₩35M</span>
                                            <span>진행 중</span>
                                        </div>
                                        <div className="site-sheet-row">
                                            <span>Enterprise Sync</span>
                                            <span>₩62M</span>
                                            <span>초과 달성</span>
                                        </div>
                                        <div className="site-sheet-row total">
                                            <span>B5 합계</span>
                                            <span>₩{demoTotal.toLocaleString("ko-KR")}</span>
                                            <span>{demoTotal >= 120_000_000 ? "목표 달성" : "미달"}</span>
                                        </div>
                                    </div>
                                </div>

                                <div className="site-wb-pane">
                                    <div className="site-pane-head">
                                        <span>Docs</span>
                                        <code>{"{{sheet-q4-rev!B5}}"}</code>
                                    </div>
                                    <div className="site-doc-mini">
                                        <div className="site-doc-mini-h1">Q4 제품 전략 보고서</div>
                                        <p>
                                            3개 제품군 기준 Q4 실시간 총 매출은{" "}
                                            <span className="site-binding-token">₩{demoTotal.toLocaleString("ko-KR")}</span>
                                            이며, 제품군 평균은{" "}
                                            <span className="site-binding-token">₩{demoAvg.toLocaleString("ko-KR")}</span>
                                            으로 집계되었습니다.
                                        </p>
                                        <div className="site-doc-mini-note">
                                            Sheets 셀 값이 변경되면 문서 내 바인딩 토큰이 즉시 갱신됩니다.
                                        </div>
                                    </div>
                                </div>

                                <div className="site-wb-pane">
                                    <div className="site-pane-head">
                                        <span>Slides</span>
                                        <code>KPI Card · SVG</code>
                                    </div>
                                    <div className="site-slide-mini">
                                        <div className="site-slide-mini-kicker">Q4 EXECUTIVE SUMMARY</div>
                                        <div className="site-slide-mini-num">₩{demoTotal.toLocaleString("ko-KR")}</div>
                                        <div className="site-slide-mini-sub">
                                            목표 대비 {Math.round((demoTotal / 120_000_000) * 100)}% · 자동 동기화됨
                                        </div>
                                    </div>
                                </div>
                            </div>
                        </div>
                    ) : activeEditorSpec ? (
                        <div className="site-wb-editor-detail">
                            <div className="site-wb-editor-left">
                                <span className="site-mono-tag">
                                    {activeEditorSpec.index} / {activeEditorSpec.engine}
                                </span>
                                <h3>{activeEditorSpec.name}</h3>
                                <p>{activeEditorSpec.summary}</p>
                                <button
                                    type="button"
                                    className="site-cta-main"
                                    onClick={() => onLaunchEditor(activeEditorSpec.id)}
                                >
                                    {activeEditorSpec.name} 라이브 열기 <ArrowRight size={14} />
                                </button>
                            </div>
                            <ul className="site-wb-editor-list">
                                {activeEditorSpec.points.map(pt => (
                                    <li key={pt}>
                                        <Check size={14} />
                                        <span>{pt}</span>
                                    </li>
                                ))}
                            </ul>
                        </div>
                    ) : null}
                </section>

                {/* Hairline Metrics Strip */}
                <section className="site-metrics" aria-label="핵심 성능 지표">
                    <div className="site-metric">
                        <strong>41.9 KB</strong>
                        <span>초경량 앱 쉘 (gzip 13.8 KB)</span>
                    </div>
                    <div className="site-metric">
                        <strong>23 Tools</strong>
                        <span>HTTP &amp; Stdio MCP 네이티브</span>
                    </div>
                    <div className="site-metric">
                        <strong>33+ Fns</strong>
                        <span>교차 시트 · 스파크라인 · 커스텀 수식</span>
                    </div>
                    <div className="site-metric">
                        <strong>7 Packages</strong>
                        <span>npm v0.4.0 · Headless Node.js</span>
                    </div>
                </section>

                {/* 4 Editors Architectural Hairline Grid */}
                <section id="editors" className="site-section">
                    <div className="site-section-head">
                        <span className="site-section-tag">HYBRID ENGINE</span>
                        <h2>각 도메인에 가장 알맞은 렌더러를 조합했습니다</h2>
                        <p>
                            문서까지 억지로 Canvas로 그리지 않습니다. Native DOM, Canvas 2D, SVG의 강점만 선택해
                            한글 IME 완성도와 60fps 캔버스 성능을 함께 확보했습니다.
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
                                        : Workflow;
                            return (
                                <article key={ed.id} className="site-editor-cell">
                                    <div className="site-editor-cell-top">
                                        <span className="site-editor-num">
                                            {ed.index} / {ed.engine}
                                        </span>
                                        <Icon size={17} strokeWidth={1.6} color="#52525b" />
                                    </div>
                                    <h3>{ed.name}</h3>
                                    <p>{ed.summary}</p>
                                    <ul>
                                        {ed.points.map(pt => (
                                            <li key={pt}>
                                                <span className="site-bullet-dash" aria-hidden="true">—</span>
                                                <span>{pt}</span>
                                            </li>
                                        ))}
                                    </ul>
                                    <button
                                        type="button"
                                        className="site-cell-link"
                                        onClick={() => onLaunchEditor(ed.id)}
                                    >
                                        {ed.name} 열기 <ArrowRight size={13} />
                                    </button>
                                </article>
                            );
                        })}
                    </div>
                </section>

                {/* AI Agent Harness & SDK */}
                <section id="harness" className="site-section">
                    <div className="site-section-head">
                        <span className="site-section-tag">AI AGENT HARNESS</span>
                        <h2>에이전트가 안전하게 읽고, 수정하고, 검증합니다</h2>
                        <p>
                            원본 문서를 덮어쓰지 않고 워크트리에서 편집·린트·SVG 시각 검증까지 마친 뒤
                            충돌이 없을 때만 머지합니다.
                        </p>
                    </div>

                    <div className="site-harness-grid">
                        <div className="site-harness-list">
                            <div className="site-harness-item">
                                <span className="site-item-idx">01</span>
                                <div>
                                    <h4>Isolated AI Worktree</h4>
                                    <p>
                                        Docs·Sheets·Slides 전체를 메모리에서 복제해 원본과 격리된 상태로 멀티 문서 편집을 수행합니다.
                                    </p>
                                </div>
                            </div>
                            <div className="site-harness-item">
                                <span className="site-item-idx">02</span>
                                <div>
                                    <h4>Headless Lint + SVG 시각 피드백</h4>
                                    <p>
                                        브라우저 없이 Node.js에서 수식 오류(<code>#REF!</code>), 유효성 위반, 슬라이드 개체 겹침을 감지하고 <code>autoFixLayout()</code>으로 수정합니다.
                                    </p>
                                </div>
                            </div>
                            <div className="site-harness-item">
                                <span className="site-item-idx">03</span>
                                <div>
                                    <h4>Plugin API &amp; 3-Way 충돌 감지</h4>
                                    <p>
                                        <code>office.use(plugin)</code>으로 커스텀 수식·Lint·MCP 도구를 확장하며, 사람의 <code>⌘Z</code> Undo 스택은 완벽히 격리됩니다.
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
                                        {tab.label}
                                    </button>
                                ))}
                                <button
                                    type="button"
                                    className="site-code-copy"
                                    onClick={() => handleCopy(currentTab.id, currentTab.code)}
                                >
                                    {copiedId === currentTab.id ? <><Check size={12} /> 복사됨</> : <><Copy size={12} /> 복사</>}
                                </button>
                            </div>
                            <div className="site-code-body">
                                <pre><code>{currentTab.code}</code></pre>
                            </div>
                        </div>
                    </div>
                </section>

                {/* Architectural Comparison Table */}
                <section id="compare" className="site-section">
                    <div className="site-section-head">
                        <span className="site-section-tag">ARCHITECTURE</span>
                        <h2>기존 오피스 SDK 및 로컬 에디터와의 차이</h2>
                    </div>

                    <div className="site-compare-wrap">
                        <table className="site-compare-table">
                            <thead>
                                <tr>
                                    <th>기준</th>
                                    <th className="primary-col">BaroCSS Office</th>
                                    <th>대형 Canvas SDK</th>
                                    <th>로컬 파일 기반 에디터</th>
                                </tr>
                            </thead>
                            <tbody>
                                <tr>
                                    <td>실시간 협업 데이터 모델</td>
                                    <td className="primary-col">단일 오픈소스 RGA CRDT 내장</td>
                                    <td>별도 유료 협업 서버 필요</td>
                                    <td>파일 덮어쓰기 (<code>.bak</code>)</td>
                                </tr>
                                <tr>
                                    <td>앱 쉘 번들 크기</td>
                                    <td className="primary-col">41.9 KB (gzip 13.8 KB)</td>
                                    <td>수 MB (대형 DI 플러그인)</td>
                                    <td>데스크톱 바이너리 종속</td>
                                </tr>
                                <tr>
                                    <td>Docs 한글 IME &amp; DOM</td>
                                    <td className="primary-col">Native DOM + CRDT</td>
                                    <td>Canvas 텍스트 자체 구현</td>
                                    <td>포맷별 개별 파서 조합</td>
                                </tr>
                                <tr>
                                    <td>문서 간 데이터 연동</td>
                                    <td className="primary-col">실시간 <code>{"{{sheet!B5}}"}</code> 라이브 바인딩</td>
                                    <td>개별 파일 독립 운영</td>
                                    <td>수동 복사/붙여넣기</td>
                                </tr>
                                <tr>
                                    <td>AI 에이전트 안전성</td>
                                    <td className="primary-col">Worktree 3-Way 충돌 + Undo 격리</td>
                                    <td>별도 워크플로우 구성 필요</td>
                                    <td>직접 파일 수정 위험</td>
                                </tr>
                            </tbody>
                        </table>
                    </div>
                </section>

                {/* Modular npm Packages Directory */}
                <section id="packages" className="site-section">
                    <div className="site-section-head">
                        <span className="site-section-tag">PACKAGES</span>
                        <h2>필요한 모듈만 골라 바로 임베드하세요</h2>
                        <p>모든 패키지는 strict TypeScript(NodeNext)와 브라우저/Node.js 아이소모픽 실행을 검증해 npm에 배포됩니다.</p>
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
                                    <span className="site-pkg-ver">0.4.0</span>
                                    <ArrowUpRight size={13} className="site-pkg-arrow" />
                                </div>
                                <p>{pkg.desc}</p>
                            </a>
                        ))}
                    </div>
                </section>

                {/* Minimal Closing Band (Zero Gradients) */}
                <section className="site-closing">
                    <div>
                        <h2>브라우저에서 바로 열거나, MCP로 연결하세요.</h2>
                        <p>설치나 로그인 없이 4종 CRDT 에디터를 지금 바로 실행할 수 있습니다.</p>
                    </div>
                    <div className="site-closing-actions">
                        <button type="button" className="site-cta-main" onClick={() => onLaunchEditor("doc")}>
                            Docs 열기 <ArrowRight size={15} />
                        </button>
                        <button type="button" className="site-cta-sec" onClick={() => onLaunchEditor("sheet")}>
                            Sheets 열기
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
                        <button type="button" onClick={() => onLaunchEditor("doc")}>Docs</button>
                        <button type="button" onClick={() => onLaunchEditor("sheet")}>Sheets</button>
                        <button type="button" onClick={() => onLaunchEditor("slide")}>Slides</button>
                        <button type="button" onClick={() => onLaunchEditor("board")}>Boards</button>
                        <a href="https://github.com/barocss/office" target="_blank" rel="noreferrer">GitHub</a>
                    </div>
                </div>
            </footer>
        </div>
    );
}
