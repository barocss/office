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
    onOpenDocs: (slug?: string) => void;
    onOpenShowcase: () => void;
    onOpenPlayground: () => void;
    onOpenChangelog: () => void;
}

const CODE_TABS: Array<{id: string; label: string; code: string}> = [
    {
        id: "mcp",
        label: "Claude / Codex",
        code: `# 1. Claude Code / Codex / Cursor 원클릭 설정 생성
npx @barocss/office-sdk setup --client claude --write
npx @barocss/office-sdk setup --client codex --write

# 2. 또는 직접 연결 (33 Tools + Resources + 5 Prompts)
claude mcp add barocss-office -- npx -y @barocss/office-sdk mcp --file ./workspace.json`,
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
        label: "AI 초안 검토",
        code: `import { createOfficeWorktree } from "@barocss/office-sdk";

// 원본 문서를 건드리지 않고 별도 초안 공간에서 수정
const draft = createOfficeWorktree(ws, { title: "Q4 실적 반영" });
draft.sdk.sheet("sheet-q4-rev").setCell("B2", 58_000_000);
draft.sdk.syncBindings();
draft.sdk.slide("slide-exec").autoFixLayout();

// 수식·레이아웃 검사 통과 후 승인 시에만 원본 반영
const diff = draft.diff();
draft.merge();`,
    },
    {
        id: "plugin",
        label: "플러그인 확장",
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
        label: "자동 수치 연동",
        code: `# Sheets (원본 데이터)
sheet-q4-rev!B5  =SUM(B2:B4)  ->  ₩145,000,000

# Docs (시트 수치가 바뀌면 자동 갱신)
실시간 Q4 총 매출: {{sheet-q4-rev!B5:currency => ₩145,000,000}}

# Slides (발표 자료 KPI 카드 자동 반영)
{{sheet-q4-rev!B5:currency}} / Q4 목표 초과 달성`,
    },
];

const PACKAGES = [
    {name: "@barocss/office-sdk", desc: "문서·시트·슬라이드 통합 SDK, 초안 병합, 플러그인 확장, MCP CLI"},
    {name: "@barocss/office-core", desc: "실시간 동기화 워크스페이스 및 로컬/서버 저장소 어댑터"},
    {name: "@barocss/office-schemas", desc: "문서·시트·슬라이드 공통 데이터 스키마"},
    {name: "@barocss/office-doc", desc: "문서 편집기, A4 페이지 분할, 변경 추적, DOCX 입출력"},
    {name: "@barocss/office-sheet", desc: "수식 계산(33+ 함수), 입력 검증, 피벗 요약, XLSX 입출력"},
    {name: "@barocss/office-slide", desc: "슬라이드 편집, 표·차트·연결선, PPTX 내보내기"},
    {name: "@barocss/office-ai-harness", desc: "AI 수정 제안 미리보기, 승인 워크플로, LLM 도구 실행"},
];

const EDITOR_SPECS: Array<{
    id: EditorKind;
    index: string;
    name: string;
    role: string;
    summary: string;
    points: string[];
}> = [
    {
        id: "doc",
        index: "01",
        name: "Docs",
        role: "문서 작성",
        summary: "보고서·기획서·회의록을 워드처럼 작성하고 변경 이력을 검토할 수 있습니다.",
        points: [
            "드래그로 문단 순서 변경 · 표 행/열 빠른 편집",
            "변경 추적(Track Changes) 항목별 수락 및 거절",
            "A4 페이지 인쇄 · DOCX / Markdown / HTML 내보내기",
        ],
    },
    {
        id: "sheet",
        index: "02",
        name: "Sheets & Bases",
        role: "스프레드시트 & 칸반",
        summary: "수식 계산과 데이터 검증은 물론, 같은 시트를 칸반 보드로 전환해 관리할 수 있습니다.",
        points: [
            "셀 클릭으로 수식 입력 · 범위 이름 지정 · 시트 간 참조",
            "드롭다운/체크박스 입력 검증 · 그리드↔칸반 실시간 전환",
            "스파크라인 · 피벗 요약 · CSV / XLSX 가져오기 및 내보내기",
        ],
    },
    {
        id: "slide",
        index: "03",
        name: "Slides",
        role: "프레젠테이션",
        summary: "표, 차트, 도형을 정렬 가이드에 맞춰 배치하고 바로 발표할 수 있습니다.",
        points: [
            "슬라이드 내 표 직접 편집 · 막대/선/도넛 차트 삽입",
            "개체 간격 자동 맞춤 · 도형 자석 연결선",
            "발표자 노트 모드 · 문서에서 슬라이드 자동 생성 · PPTX 저장",
        ],
    },
    {
        id: "board",
        index: "04",
        name: "Boards",
        role: "화이트보드 & 마인드맵",
        summary: "아이디어 회의와 구조 정리를 넓은 캔버스에서 자유롭게 펼칠 수 있습니다.",
        points: [
            "빈 공간 더블클릭으로 스티커 메모 즉시 작성",
            "클릭 한 번으로 하위 노드 분기 및 연결선 자동 유지",
            "자유로운 화면 확대/축소 · 실시간 공동 편집 및 실행 취소",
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
            {/* Top Navigation */}
            <header className="site-nav">
                <div className="site-nav-inner">
                    <a href="#top" className="site-brand">
                        <BrandMark />
                        <span className="site-brand-name">BaroCSS Office</span>
                        <span className="site-version-pill">0.8.0</span>
                    </a>
                    <nav className="site-nav-links" aria-label="사이트 탐색">
                        <button type="button" className="docs-nav-btn" onClick={() => onOpenDocs("getting-started")}>
                            문서
                        </button>
                        <button type="button" className="docs-nav-btn" onClick={onOpenShowcase}>
                            템플릿
                        </button>
                        <button type="button" className="docs-nav-btn" onClick={onOpenPlayground}>
                            플레이그라운드
                        </button>
                        <button type="button" className="docs-nav-btn" onClick={onOpenChangelog}>
                            변경 이력
                        </button>
                        <a href="https://github.com/barocss/office" target="_blank" rel="noreferrer">
                            GitHub <ArrowUpRight size={12} />
                        </a>
                    </nav>
                    <div className="site-nav-actions">
                        <button type="button" className="site-btn-ghost" onClick={() => onOpenDocs("getting-started")}>
                            가이드 보기
                        </button>
                        <button type="button" className="site-btn-primary" onClick={() => onLaunchEditor("doc")}>
                            바로 시작하기
                        </button>
                    </div>
                </div>
            </header>

            <main id="top" className="site-main">
                {/* Centered Hero */}
                <section className="site-hero">
                    <div className="site-eyebrow">BaroCSS Office · Open Source (MIT)</div>
                    <h1 className="site-hero-title">
                        문서, 시트, 슬라이드, 보드를
                        <br />
                        AI 에이전트와 함께 편집하세요
                    </h1>
                    <p className="site-hero-sub">
                        브라우저에서 바로 작업하고, Claude Code·Codex·Cursor를 MCP로 연결해
                        시트 집계·보고서 작성·슬라이드 정리를 한곳에서 처리할 수 있습니다.
                    </p>

                    <div className="site-hero-ctas">
                        <button type="button" className="site-cta-main" onClick={() => onLaunchEditor("doc")}>
                            문서 바로 쓰기 <ArrowRight size={15} />
                        </button>
                        <button type="button" className="site-cta-sec" onClick={() => onLaunchEditor("sheet")}>
                            시트 열기
                        </button>
                        <button type="button" className="site-cta-sec" onClick={() => onLaunchEditor("slide")}>
                            슬라이드 열기
                        </button>
                        <button type="button" className="site-cta-sec" onClick={() => onLaunchEditor("board")}>
                            화이트보드 열기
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

                {/* Interactive Live Sync Workbench */}
                <section className="site-workbench" aria-label="실시간 문서 연동 체험">
                    <div className="site-wb-bar" role="tablist">
                        <div className="site-wb-tabs">
                            <button
                                type="button"
                                role="tab"
                                aria-selected={previewTab === "sync"}
                                className={`site-wb-tab ${previewTab === "sync" ? "active" : ""}`}
                                onClick={() => setPreviewTab("sync")}
                            >
                                자동 수치 연동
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
                            {previewTab === "sync" ? "시트에서 직접 열기" : `${activeEditorSpec?.name ?? ""} 열기`}
                            <ArrowUpRight size={13} />
                        </button>
                    </div>

                    {previewTab === "sync" ? (
                        <div className="site-wb-sync">
                            <div className="site-sync-slider-row">
                                <div className="site-sync-slider-meta">
                                    <span className="site-mono-tag">시트 값 변경</span>
                                    <strong>sheet-q4-rev!B2</strong>
                                    <span className="site-muted">슬라이더를 움직여 연동 확인</span>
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
                                    aria-label="Q4 매출 시뮬레이션 슬라이더"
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
                                            <span>합계</span>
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
                                            3개 제품군 기준 Q4 총 매출은{" "}
                                            <span className="site-binding-token">₩{demoTotal.toLocaleString("ko-KR")}</span>
                                            이며, 제품군 평균은{" "}
                                            <span className="site-binding-token">₩{demoAvg.toLocaleString("ko-KR")}</span>
                                            입니다.
                                        </p>
                                        <div className="site-doc-mini-note">
                                            시트 숫자를 바꾸면 보고서와 슬라이드 수치가 자동으로 함께 바뀝니다.
                                        </div>
                                    </div>
                                </div>

                                <div className="site-wb-pane">
                                    <div className="site-pane-head">
                                        <span>Slides</span>
                                        <code>KPI 카드</code>
                                    </div>
                                    <div className="site-slide-mini">
                                        <div className="site-slide-mini-kicker">Q4 EXECUTIVE SUMMARY</div>
                                        <div className="site-slide-mini-num">₩{demoTotal.toLocaleString("ko-KR")}</div>
                                        <div className="site-slide-mini-sub">
                                            목표 대비 {Math.round((demoTotal / 120_000_000) * 100)}% · 자동 갱신됨
                                        </div>
                                    </div>
                                </div>
                            </div>
                        </div>
                    ) : activeEditorSpec ? (
                        <div className="site-wb-editor-detail">
                            <div className="site-wb-editor-left">
                                <span className="site-mono-tag">
                                    {activeEditorSpec.index} · {activeEditorSpec.role}
                                </span>
                                <h3>{activeEditorSpec.name}</h3>
                                <p>{activeEditorSpec.summary}</p>
                                <button
                                    type="button"
                                    className="site-cta-main"
                                    onClick={() => onLaunchEditor(activeEditorSpec.id)}
                                >
                                    {activeEditorSpec.name} 바로 열기 <ArrowRight size={14} />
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

                {/* Metrics Strip */}
                <section className="site-metrics" aria-label="핵심 요약">
                    <div className="site-metric">
                        <strong>4 Apps</strong>
                        <span>문서 · 시트 · 슬라이드 · 보드 통합</span>
                    </div>
                    <div className="site-metric">
                        <strong>33 MCP Tools</strong>
                        <span>Claude · Codex Resources &amp; Prompts</span>
                    </div>
                    <div className="site-metric">
                        <strong>DOCX · XLSX · PPTX</strong>
                        <span>기존 오피스 파일 가져오기 및 저장</span>
                    </div>
                    <div className="site-metric">
                        <strong>MIT Open Source</strong>
                        <span>설치·로그인 없이 바로 실행</span>
                    </div>
                </section>

                {/* 4 Editors Grid */}
                <section id="editors" className="site-section">
                    <div className="site-section-head">
                        <span className="site-section-tag">EDITORS</span>
                        <h2>하나의 워크스페이스에서 4가지 작업을 끝내세요</h2>
                        <p>
                            보고서 작성, 데이터 집계, 발표 자료, 아이디어 정리까지 별도 툴을 오갈 필요 없이
                            데이터가 그대로 이어집니다.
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
                                            {ed.index} · {ed.role}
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
                                    <div style={{display: "flex", alignItems: "center", gap: 8}}>
                                        <button
                                            type="button"
                                            className="site-cell-link"
                                            onClick={() => onLaunchEditor(ed.id)}
                                        >
                                            {ed.name} 열기 <ArrowRight size={13} />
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
                                                            : "editors/boards",
                                                )
                                            }
                                        >
                                            사용 가이드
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
                        <h2>AI가 문서를 망치지 않도록 안전하게 협업합니다</h2>
                        <p>
                            AI 에이전트가 바로 원본을 덮어쓰지 않습니다. 초안을 따로 만들어 검사한 뒤,
                            내가 승인할 때만 반영됩니다.
                        </p>
                    </div>

                    <div className="site-harness-grid">
                        <div className="site-harness-list">
                            <div className="site-harness-item">
                                <span className="site-item-idx">01</span>
                                <div>
                                    <h4>원본과 분리된 AI 초안 작업</h4>
                                    <p>
                                        AI가 문서·시트·슬라이드를 수정할 때 별도 작업 공간에서 먼저 변경해 원본이 깨지지 않습니다.
                                    </p>
                                </div>
                            </div>
                            <div className="site-harness-item">
                                <span className="site-item-idx">02</span>
                                <div>
                                    <h4>수식 오류·겹침 자동 검사</h4>
                                    <p>
                                        잘못된 수식(<code>#REF!</code>), 입력 규칙 위반, 슬라이드 개체 겹침을 반영 전에 자동으로 찾아 고칩니다.
                                    </p>
                                </div>
                            </div>
                            <div className="site-harness-item">
                                <span className="site-item-idx">03</span>
                                <div>
                                    <h4>내 실행 취소(⌘Z)와 완벽 분리</h4>
                                    <p>
                                        AI 수정 내역을 수락·거절해도 내가 작업하던 <code>⌘Z</code> 기록은 그대로 유지되며, <code>office.use()</code>로 사내 수식과 규칙을 추가할 수 있습니다.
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

                {/* Comparison Table */}
                <section id="compare" className="site-section">
                    <div className="site-section-head">
                        <span className="site-section-tag">COMPARISON</span>
                        <h2>기존 문서 도구와 무엇이 다른가요</h2>
                    </div>

                    <div className="site-compare-wrap">
                        <table className="site-compare-table">
                            <thead>
                                <tr>
                                    <th>항목</th>
                                    <th className="primary-col">BaroCSS Office</th>
                                    <th>기존 웹 오피스 SDK</th>
                                    <th>데스크톱 오피스</th>
                                </tr>
                            </thead>
                            <tbody>
                                <tr>
                                    <td>시트 숫자가 바뀔 때</td>
                                    <td className="primary-col">보고서·슬라이드 수치 자동 갱신</td>
                                    <td>직접 복사해서 붙여넣기</td>
                                    <td>파일마다 따로 수정</td>
                                </tr>
                                <tr>
                                    <td>AI 에이전트 연동</td>
                                    <td className="primary-col">MCP 33 도구 + Resources + Prompts (Claude/Codex 원클릭)</td>
                                    <td>별도 API 연동 개발 필요</td>
                                    <td>원본 파일 직접 덮어쓰기 위험</td>
                                </tr>
                                <tr>
                                    <td>실시간 공동 편집</td>
                                    <td className="primary-col">무료 오픈소스 기본 내장</td>
                                    <td>유료 엔터프라이즈 플랜 필요</td>
                                    <td>파일 잠금 또는 사본 충돌</td>
                                </tr>
                                <tr>
                                    <td>시트 데이터 관리</td>
                                    <td className="primary-col">그리드 ↔ 칸반 ↔ 타임라인(간트) + 상세 드로어</td>
                                    <td>표 화면만 제공</td>
                                    <td>별도 프로젝트 관리 툴 필요</td>
                                </tr>
                                <tr>
                                    <td>사내 앱 임베드</td>
                                    <td className="primary-col">필요한 npm 패키지만 가볍게 설치</td>
                                    <td>무거운 전체 번들 및 라이선스 필요</td>
                                    <td>웹 서비스 임베드 불가</td>
                                </tr>
                            </tbody>
                        </table>
                    </div>
                </section>

                {/* Packages Directory */}
                <section id="packages" className="site-section">
                    <div className="site-section-head">
                        <span className="site-section-tag">FOR DEVELOPERS</span>
                        <h2>사내 서비스나 AI 에이전트에 바로 붙일 수 있습니다</h2>
                        <p>전체 오피스 대신 필요한 기능만 npm 패키지로 설치해 브라우저나 Node.js에서 바로 사용할 수 있습니다.</p>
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
                                    <span className="site-pkg-ver">0.8.0</span>
                                    <ArrowUpRight size={13} className="site-pkg-arrow" />
                                </div>
                                <p>{pkg.desc}</p>
                            </a>
                        ))}
                    </div>
                </section>

                {/* Closing Band */}
                <section className="site-closing">
                    <div>
                        <h2>지금 브라우저에서 바로 써보세요.</h2>
                        <p>회원가입이나 설치 없이 문서·시트·슬라이드·보드를 바로 열 수 있습니다.</p>
                    </div>
                    <div className="site-closing-actions">
                        <button type="button" className="site-cta-main" onClick={() => onLaunchEditor("doc")}>
                            문서 바로 쓰기 <ArrowRight size={15} />
                        </button>
                        <button type="button" className="site-cta-sec" onClick={() => onOpenDocs("getting-started")}>
                            문서 가이드 보기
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
                        <button type="button" onClick={() => onOpenDocs("getting-started")}>문서</button>
                        <button type="button" onClick={onOpenShowcase}>템플릿</button>
                        <button type="button" onClick={onOpenChangelog}>변경 이력</button>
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
