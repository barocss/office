import {useState} from "react";
import {
    Activity,
    ArrowRight,
    BarChart3,
    Check,
    Code2,
    Copy,
    Cpu,
    Database,
    FileSpreadsheet,
    FileText,
    GitBranch,
    Layers,
    Package,
    Presentation,
    ShieldCheck,
    Sparkles,
    Terminal,
    Workflow,
    Zap,
} from "lucide-react";

interface LandingSiteProps {
    onLaunchEditor: (kind: "doc" | "sheet" | "slide" | "board") => void;
}

const CODE_TABS: Array<{id: string; label: string; lang: string; code: string}> = [
    {
        id: "mcp",
        label: "MCP (Claude / Codex / Cursor)",
        lang: "json",
        code: `// .mcp.json — 23개 AI 에이전트 오피스 도구 10초 연동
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
        label: "Headless Node.js SDK",
        lang: "typescript",
        code: `import { Workspace } from "@barocss/office-core";
import { createOffice } from "@barocss/office-sdk";

const ws = new Workspace({ actor: "ai_agent" });
const office = createOffice(ws);

// 1. Fluent RangeFacade + Named Ranges + Data Validation
const sheet = office.sheet("sheet-q4-rev");
sheet.defineNamedRange("Q4_REV", "B2:B4");
sheet.range("D2:D4").setValidation({ type: "list", options: ["초과 달성", "진행 중", "미달"] });
sheet.setCell("B2", 58_000_000);
const total = sheet.evaluateCell("B5"); // =SUM(Q4_REV) -> 155_000_000

// 2. Docs & Slides 실시간 바인딩 동기화 + Portable Agent Skill 설치
office.syncBindings();
// $ npx @barocss/office-sdk skill install --target claude`,
    },
    {
        id: "worktree",
        label: "Git식 AI Worktree PR",
        lang: "typescript",
        code: `import { createOfficeWorktree } from "@barocss/office-sdk";

// 원본을 건드리지 않고 Docs + Sheets + Slides 전체를 격리 분기
const wt = createOfficeWorktree(ws, { title: "Q4 실적 반영" });
wt.sdk.sheet("sheet-q4-rev").setCell("B2", 58_000_000);
wt.sdk.syncBindings();
wt.sdk.slide("slide-exec").autoFixLayout();

// 구조/수식/레이아웃 Lint + 3-Way 충돌 검사 후 안전하게 머지
const diff = wt.diff();
const report = wt.merge(); // 충돌 시 WorktreeConflictError로 안전 차단`,
    },
    {
        id: "plugin",
        label: "Plugin API (office.use)",
        lang: "typescript",
        code: `import { createOffice } from "@barocss/office-sdk";

const office = createOffice(ws).use({
  name: "finance-compliance-pack",
  // 1. 커스텀 스프레드시트 수식 등록 (=MARGIN(B2, C2))
  formulas: {
    MARGIN: ([rev, cost]) => Math.round(((Number(rev) - Number(cost)) / Number(rev)) * 1000) / 10,
  },
  // 2. 조직 전용 자동 Lint 규칙 추가
  lintRules: [({ kind, unitId, office }) => {
    if (kind === "doc" && office.doc(unitId).readText().includes("SECRET-KEY"))
      return [{ unitId, kind, severity: "error", code: "SECRET_LEAK", message: "민감 키 노출", location: "doc" }];
    return [];
  }],
});`,
    },
    {
        id: "binding",
        label: "Cross-Unit 라이브 바인딩",
        lang: "text",
        code: `# Sheets (Single Source of Truth)
sheet-q4-rev!B5  =SUM(B2:B4)  ->  ₩145,000,000

# Docs (클릭 인스펙터 칩으로 자동 렌더링)
실시간 Q4 총 매출: {{sheet-q4-rev!B5:currency => ₩145,000,000}}

# Slides (KPI 카드 & SVG 프리뷰 자동 동기화)
{{sheet-q4-rev!B5:currency}} / Q4 목표 초과 달성`,
    },
];

const PACKAGES = [
    {name: "@barocss/office-sdk", desc: "Isomorphic SDK, Worktree, Live Binding, Linter, SVG Preview & Stdio MCP CLI"},
    {name: "@barocss/office-core", desc: "Unified Workspace, DocUnit, SheetUnit & CRDT Sync Providers"},
    {name: "@barocss/office-schemas", desc: "Deterministic doc-sync CRDT Schemas for Docs, Sheets & Slides"},
    {name: "@barocss/office-doc", desc: "ProseMirror-free Native DOM Word Engine, A4 Pagination, Track Changes & DOCX"},
    {name: "@barocss/office-sheet", desc: "Safe AST Formula Engine (33+ fns), Cross-Sheet Refs, Sparklines, Pivot & XLSX"},
    {name: "@barocss/office-slide", desc: "Absolute-Coordinate Canvas Model, Smart Connectors, Charts, Tables & PPTX"},
    {name: "@barocss/office-ai-harness", desc: "AI Proposal Diff Preview, Human Undo Isolation & LLM Tool Loop"},
];

export default function LandingSite({onLaunchEditor}: LandingSiteProps) {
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

    return (
        <div className="site-shell">
            {/* Sticky Minimal Navigation */}
            <header className="site-nav">
                <div className="site-nav-inner">
                    <div className="site-brand">
                        <span className="site-brand-mark" aria-hidden="true">
                            <Sparkles size={15} />
                        </span>
                        <span className="site-brand-name">BaroCSS Office</span>
                        <span className="site-version-pill">CRDT · MCP</span>
                    </div>
                    <nav className="site-nav-links" aria-label="사이트 탐색">
                        <a href="#editors">에디터</a>
                        <a href="#harness">AI Harness</a>
                        <a href="#compare">아키텍처</a>
                        <a href="#packages">SDK 패키지</a>
                        <a href="https://github.com/barocss/office" target="_blank" rel="noreferrer">GitHub ↗</a>
                    </nav>
                    <div className="site-nav-actions">
                        <button type="button" className="site-btn-ghost" onClick={() => onLaunchEditor("sheet")}>
                            Sheets
                        </button>
                        <button type="button" className="site-btn-primary" onClick={() => onLaunchEditor("doc")}>
                            라이브 에디터 열기 <ArrowRight size={14} />
                        </button>
                    </div>
                </div>
            </header>

            <main className="site-main">
                {/* Hero Section (Above the Fold) */}
                <section className="site-hero">
                    <div className="site-hero-copy">
                        <div className="site-eyebrow">
                            <Zap size={12} /> The Open-Source CRDT Office Harness for AI Agents
                        </div>
                        <h1 className="site-hero-title">
                            사람과 AI 에이전트가<br />
                            <span>실시간 협업하는</span> 차세대 오피스
                        </h1>
                        <p className="site-hero-sub">
                            Docs · Sheets (+Bases) · Slides · Boards를 단일 <code>@barocss/doc-sync</code> CRDT 위에 구축했습니다.
                            초경량 쉘, Git식 Worktree PR, 플러그인 훅(<code>office.use</code>), 23개 MCP 도구로
                            Claude Code·Codex·Cursor와 즉시 연결하세요.
                        </p>

                        <div className="site-hero-ctas">
                            <button type="button" className="site-cta-main" onClick={() => onLaunchEditor("doc")}>
                                <FileText size={16} /> Docs 바로 열기 <ArrowRight size={15} />
                            </button>
                            <button type="button" className="site-cta-sec" onClick={() => onLaunchEditor("sheet")}>
                                <FileSpreadsheet size={16} color="#059669" /> Sheets
                            </button>
                            <button type="button" className="site-cta-sec" onClick={() => onLaunchEditor("slide")}>
                                <Presentation size={16} color="#d97706" /> Slides
                            </button>
                            <button type="button" className="site-cta-sec" onClick={() => onLaunchEditor("board")}>
                                <Workflow size={16} color="#7c3aed" /> Boards
                            </button>
                        </div>

                        <div className="site-cli-pill">
                            <Terminal size={14} color="#6366f1" />
                            <code>npx @barocss/office-sdk mcp --file workspace.json</code>
                            <button
                                type="button"
                                className="site-copy-mini"
                                onClick={() => handleCopy("hero-cli", "npx @barocss/office-sdk mcp --file workspace.json")}
                            >
                                {copiedId === "hero-cli" ? <><Check size={12} /> 복사됨</> : <><Copy size={12} /> 복사</>}
                            </button>
                        </div>
                    </div>

                    {/* Interactive Outcome Demo: Real-Time Cross-Unit Binding Simulator */}
                    <div className="site-hero-demo" aria-label="실시간 크로스 유닛 동기화 인터랙티브 데모">
                        <div className="site-demo-header">
                            <span className="site-demo-dot red" />
                            <span className="site-demo-dot amber" />
                            <span className="site-demo-dot green" />
                            <span className="site-demo-caption">Live Cross-Unit CRDT Sync Demo</span>
                            <span className="site-demo-badge">1 Sheet → Docs &amp; Slides 자동 동기화</span>
                        </div>

                        <div className="site-demo-control">
                            <div className="site-demo-control-top">
                                <span>
                                    <Database size={13} color="#059669" /> <strong>sheet-q4-rev!B2</strong> (Docs Word Engine 매출 조절)
                                </span>
                                <span className="site-demo-val">
                                    ₩{demoDocsRev.toLocaleString("ko-KR")}
                                    {demoDeltaPct !== 0 && (
                                        <em className={demoDeltaPct > 0 ? "pos" : "neg"}>
                                            {demoDeltaPct > 0 ? `+${demoDeltaPct}%` : `${demoDeltaPct}%`}
                                        </em>
                                    )}
                                </span>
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

                        <div className="site-demo-grid">
                            <div className="site-demo-card sheet">
                                <div className="site-demo-card-head">
                                    <FileSpreadsheet size={13} color="#059669" /> Sheets · <code>=SUM(B2:B4)</code>
                                </div>
                                <div className="site-demo-rows">
                                    <div><span>Docs Word</span><strong>₩{(demoDocsRev / 1_000_000).toFixed(0)}M</strong></div>
                                    <div><span>Sheets Canvas</span><strong>₩35M</strong></div>
                                    <div><span>Enterprise Sync</span><strong>₩62M</strong></div>
                                    <div className="total"><span>B5 합계</span><strong>₩{demoTotal.toLocaleString("ko-KR")}</strong></div>
                                </div>
                            </div>

                            <div className="site-demo-stack">
                                <div className="site-demo-card doc">
                                    <div className="site-demo-card-head">
                                        <FileText size={13} color="#2563eb" /> Docs · 실시간 바인딩 칩
                                    </div>
                                    <p className="site-demo-doc-line">
                                        Q4 총 매출은{" "}
                                        <span className="site-live-chip">⚡ ₩{demoTotal.toLocaleString("ko-KR")}</span>{" "}
                                        (평균 <span className="site-live-chip">⚡ ₩{demoAvg.toLocaleString("ko-KR")}</span>) 달성!
                                    </p>
                                </div>

                                <div className="site-demo-card slide">
                                    <div className="site-demo-card-head">
                                        <Presentation size={13} color="#d97706" /> Slides · 임원 보고 KPI 카드
                                    </div>
                                    <div className="site-demo-kpi">
                                        <div className="site-demo-kpi-num">₩{demoTotal.toLocaleString("ko-KR")}</div>
                                        <div className="site-demo-kpi-sub">Q4 실시간 총 매출 · <code>sheet-q4-rev!B5</code></div>
                                    </div>
                                </div>
                            </div>
                        </div>
                    </div>
                </section>

                {/* Metrics Proof Bar */}
                <section className="site-metrics" aria-label="핵심 성능 지표">
                    <div className="site-metric">
                        <strong>37.7 KB</strong>
                        <span>초경량 앱 쉘 (gzip 12.6KB)</span>
                    </div>
                    <div className="site-metric">
                        <strong>23 Tools</strong>
                        <span>HTTP &amp; Stdio MCP 네이티브</span>
                    </div>
                    <div className="site-metric">
                        <strong>33+ Fns</strong>
                        <span>교차 시트 · 스파크라인 · 피벗</span>
                    </div>
                    <div className="site-metric">
                        <strong>7 Packages</strong>
                        <span>npm 배포 완료 · Headless Node.js</span>
                    </div>
                </section>

                {/* 3 Editors Deep Showcase */}
                <section id="editors" className="site-section">
                    <div className="site-section-head">
                        <span className="site-section-tag">HYBRID ENGINE ARCHITECTURE</span>
                        <h2>각 에디터에 가장 날렵한 엔진을 조합했습니다</h2>
                        <p>문서까지 억지로 Canvas로 그리지 않습니다. DOM · Canvas 2D · SVG의 장점만 취해 속도와 한글 IME 품질을 동시에 잡았습니다.</p>
                    </div>

                    <div className="site-editor-cards">
                        <article className="site-editor-card">
                            <div className="site-editor-icon blue"><FileText size={20} /></div>
                            <h3>Docs · Native DOM Word</h3>
                            <p>ProseMirror와 contenteditable 없이 <code>doc-sync</code> CRDT 위에 직접 구현한 네이티브 워드 엔진.</p>
                            <ul>
                                <li><Check size={13} /><span>블록 거터 핸들(<code>+</code> / <code>⋮⋮</code>) &amp; 드래그 순서 재정렬</span></li>
                                <li><Check size={13} /><span>Track Changes 건별 수락/거절 &amp; 인라인 링크 팝오버</span></li>
                                <li><Check size={13} /><span>표 엣지 빠른 행/열 추가, 코드 복사 헤더, A4 &amp; DOCX</span></li>
                            </ul>
                            <button type="button" className="site-card-cta blue" onClick={() => onLaunchEditor("doc")}>
                                Docs 에디터 체험하기 <ArrowRight size={14} />
                            </button>
                        </article>

                        <article className="site-editor-card">
                            <div className="site-editor-icon green"><FileSpreadsheet size={20} /></div>
                            <h3>Sheets · Canvas 2D Grid</h3>
                            <p>60fps 고성능 Canvas 2D 스프레드시트와 안전한 AST 수식 엔진 (<code>eval()</code> 제로).</p>
                            <ul>
                                <li><Check size={13} /><span>클릭/드래그 수식 빌더, <strong>Named Ranges</strong> &amp; 6색 참조 하이라이트</span></li>
                                <li><Check size={13} /><span><strong>Bases 실시간 그리드↔칸반 뷰</strong> &amp; 드롭다운·체크박스 데이터 유효성</span></li>
                                <li><Check size={13} /><span>다중 시트 교차 수식(<code>'시트'!B2:B4</code>), <code>SPARKLINE()</code>, 피벗, XLSX</span></li>
                            </ul>
                            <button type="button" className="site-card-cta green" onClick={() => onLaunchEditor("sheet")}>
                                Sheets 에디터 체험하기 <ArrowRight size={14} />
                            </button>
                        </article>

                        <article className="site-editor-card">
                            <div className="site-editor-icon amber"><Presentation size={20} /></div>
                            <h3>Slides · Keynote / Figma Studio</h3>
                            <p>1280×720 절대좌표 디자인 캔버스와 60fps 마그네틱 스마트 커넥터·발표 모드.</p>
                            <ul>
                                <li><Check size={13} /><span>네이티브 인라인 편집 표(<code>table</code>) &amp; 실시간 SVG 차트(막대/선/도넛)</span></li>
                                <li><Check size={13} /><span>Figma급 등간격 거리 가이드(<code>px</code>) &amp; 실시간 좌표/크기/각도 HUD</span></li>
                                <li><Check size={13} /><span>발표자 노트·다음 슬라이드 미리보기, Docs→Deck 자동 생성, PPTX</span></li>
                            </ul>
                            <button type="button" className="site-card-cta amber" onClick={() => onLaunchEditor("slide")}>
                                Slides 에디터 체험하기 <ArrowRight size={14} />
                            </button>
                        </article>

                        <article className="site-editor-card">
                            <div className="site-editor-icon violet"><Workflow size={20} /></div>
                            <h3>Boards · Infinite Whiteboard</h3>
                            <p>Univer Boards / FigJam 스타일의 무한 캔버스 화이트보드 &amp; 실시간 CRDT 마인드맵.</p>
                            <ul>
                                <li><Check size={13} /><span>무한 팬/줌 도트 그리드 &amp; 빈 공간 더블클릭 즉시 스티커 메모 생성</span></li>
                                <li><Check size={13} /><span>1클릭 <strong>하위 노드 분기</strong> &amp; 실시간 자석 베지어 곡선 연결선</span></li>
                                <li><Check size={13} /><span><code>doc-sync</code> 실시간 협업·Undo/Redo·헤드리스 SVG 프리뷰 완벽 연동</span></li>
                            </ul>
                            <button type="button" className="site-card-cta violet" onClick={() => onLaunchEditor("board")}>
                                Boards 화이트보드 체험하기 <ArrowRight size={14} />
                            </button>
                        </article>
                    </div>
                </section>

                {/* AI Agent Harness Section */}
                <section id="harness" className="site-section">
                    <div className="site-section-head">
                        <span className="site-section-tag">AI AGENT HARNESS</span>
                        <h2>Claude Code · Codex · Cursor를 위한 오피스 런타임</h2>
                        <p>AI가 원본 문서를 망가뜨리지 않고 브랜치에서 편집·린트·SVG 시각 검증 후 안전하게 머지합니다.</p>
                    </div>

                    <div className="site-harness-grid">
                        <div className="site-harness-steps">
                            <div className="site-step-card">
                                <div className="site-step-icon"><GitBranch size={17} /></div>
                                <div>
                                    <h4>1. Isolated AI Worktree 분기</h4>
                                    <p>Docs·Sheets·Slides 전체를 메모리에서 즉시 복제해 원본을 건드리지 않고 멀티 문서 동시 편집을 수행합니다.</p>
                                </div>
                            </div>
                            <div className="site-step-card">
                                <div className="site-step-icon"><Activity size={17} /></div>
                                <div>
                                    <h4>2. Headless Lint + SVG 시각 검증</h4>
                                    <p>브라우저 없이 Node.js에서 수식 오류(<code>#REF!</code>), 빈 헤더, 슬라이드 개체 겹침을 자동 감지하고 <code>autoFixLayout()</code>으로 자가 수정합니다.</p>
                                </div>
                            </div>
                            <div className="site-step-card">
                                <div className="site-step-icon"><ShieldCheck size={17} /></div>
                                <div>
                                    <h4>3. 3-Way 충돌 감지 &amp; 사람 Undo 격리</h4>
                                    <p>사람이 그사이 수정한 블록/셀과 충돌하면 안전하게 차단하며, AI 편집은 사람의 <code>⌘Z</code> Undo 스택과 완벽히 격리됩니다.</p>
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
                                        <Code2 size={12} /> {tab.label}
                                    </button>
                                ))}
                            </div>
                            <div className="site-code-body">
                                <button
                                    type="button"
                                    className="site-code-copy"
                                    onClick={() => handleCopy(currentTab.id, currentTab.code)}
                                >
                                    {copiedId === currentTab.id ? <><Check size={12} /> 복사됨</> : <><Copy size={12} /> 코드 복사</>}
                                </button>
                                <pre><code>{currentTab.code}</code></pre>
                            </div>
                        </div>
                    </div>
                </section>

                {/* Architectural Comparison Table */}
                <section id="compare" className="site-section">
                    <div className="site-section-head">
                        <span className="site-section-tag">WHY BAROCSS OFFICE</span>
                        <h2>기존 오피스 SDK·레거시 에디터와 무엇이 다른가요?</h2>
                    </div>

                    <div className="site-compare-wrap">
                        <table className="site-compare-table">
                            <thead>
                                <tr>
                                    <th>아키텍처 기준</th>
                                    <th className="highlight">BaroCSS Office</th>
                                    <th>무거운 Canvas SDK (Univer류)</th>
                                    <th>로컬 파일 기반 에디터</th>
                                </tr>
                            </thead>
                            <tbody>
                                <tr>
                                    <td>실시간 협업 데이터 모델</td>
                                    <td className="highlight"><strong>단일 오픈소스 RGA CRDT 기본 내장</strong></td>
                                    <td>유료 Pro 확장 필요</td>
                                    <td>파일 덮어쓰기 (<code>.bak</code>)</td>
                                </tr>
                                <tr>
                                    <td>앱 쉘 번들 크기</td>
                                    <td className="highlight"><strong>37.7 KB (gzip 12.6 KB)</strong></td>
                                    <td>수 MB (대형 DI 플러그인)</td>
                                    <td>데스크톱 바이너리 종속</td>
                                </tr>
                                <tr>
                                    <td>Docs 한글 IME &amp; DOM 품질</td>
                                    <td className="highlight"><strong>Native DOM + CRDT (완벽 호환)</strong></td>
                                    <td>Canvas 텍스트 커스텀 구현</td>
                                    <td>포맷별 개별 파서 조합</td>
                                </tr>
                                <tr>
                                    <td>Docs ↔ Sheets ↔ Slides 연동</td>
                                    <td className="highlight"><strong>실시간 <code>{"{{sheet!B5}}"}</code> 라이브 바인딩</strong></td>
                                    <td>개별 문서 독립 운영</td>
                                    <td>수동 복사/붙여넣기</td>
                                </tr>
                                <tr>
                                    <td>AI 에이전트 안전성</td>
                                    <td className="highlight"><strong>Worktree 3-Way 충돌 + 사람 Undo 격리</strong></td>
                                    <td>별도 워크플로우 구성 필요</td>
                                    <td>직접 파일 수정 위험</td>
                                </tr>
                            </tbody>
                        </table>
                    </div>
                </section>

                {/* Published npm Packages */}
                <section id="packages" className="site-section">
                    <div className="site-section-head">
                        <span className="site-section-tag">MODULAR NPM PACKAGES</span>
                        <h2>필요한 엔진만 골라 바로 임베드하세요</h2>
                        <p>모든 패키지는 strict TypeScript(NodeNext)와 브라우저/Node.js 아이소모픽 실행을 검증해 npm에 배포되어 있습니다.</p>
                    </div>

                    <div className="site-pkg-grid">
                        {PACKAGES.map(pkg => (
                            <a
                                key={pkg.name}
                                className="site-pkg-card"
                                href={`https://www.npmjs.com/package/${pkg.name}`}
                                target="_blank"
                                rel="noreferrer"
                            >
                                <div className="site-pkg-head">
                                    <Package size={15} color="#4f46e5" />
                                    <code>{pkg.name}</code>
                                </div>
                                <p>{pkg.desc}</p>
                            </a>
                        ))}
                    </div>
                </section>

                {/* Final CTA */}
                <section className="site-final-cta">
                    <div className="site-final-inner">
                        <div className="site-final-icons">
                            <Cpu size={20} />
                            <Layers size={20} />
                            <BarChart3 size={20} />
                        </div>
                        <h2>지금 브라우저에서 바로 실행해 보세요</h2>
                        <p>회원가입이나 설치 없이 풀블리드 Docs · Sheets · Slides CRDT 에디터를 0.1초 만에 열 수 있습니다.</p>
                        <div className="site-hero-ctas" style={{justifyContent: "center"}}>
                            <button type="button" className="site-cta-main" onClick={() => onLaunchEditor("doc")}>
                                Docs 열기 <ArrowRight size={15} />
                            </button>
                            <button type="button" className="site-cta-sec" onClick={() => onLaunchEditor("sheet")}>
                                Sheets 열기
                            </button>
                            <button type="button" className="site-cta-sec" onClick={() => onLaunchEditor("slide")}>
                                Slides 열기
                            </button>
                        </div>
                    </div>
                </section>
            </main>

            <footer className="site-footer">
                <div className="site-footer-inner">
                    <span>© 2026 BaroCSS Office · Powered by <code>@barocss/doc-sync</code> CRDT</span>
                    <div className="site-footer-links">
                        <a href="https://github.com/barocss/office" target="_blank" rel="noreferrer">GitHub (barocss/office)</a>
                        <a href="https://github.com/barocss/doc-sync" target="_blank" rel="noreferrer">doc-sync CRDT</a>
                        <button type="button" onClick={() => onLaunchEditor("doc")}>Docs</button>
                        <button type="button" onClick={() => onLaunchEditor("sheet")}>Sheets</button>
                        <button type="button" onClick={() => onLaunchEditor("slide")}>Slides</button>
                    </div>
                </div>
            </footer>
        </div>
    );
}
