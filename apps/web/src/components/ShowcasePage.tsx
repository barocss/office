import {useState} from "react";
import {ArrowRight, ArrowUpRight, FileSpreadsheet, FileText, Presentation, Workflow} from "lucide-react";

export type TemplateId =
    | "tpl-saas-pnl"
    | "tpl-sprint-kanban"
    | "tpl-prd-spec"
    | "tpl-meeting-notes"
    | "tpl-pitch-deck"
    | "tpl-product-roadmap";

export interface ShowcaseTemplate {
    id: TemplateId;
    kind: "doc" | "sheet" | "slide" | "board";
    category: "문서" | "시트 & 칸반" | "프레젠테이션" | "화이트보드";
    title: string;
    summary: string;
    highlights: string[];
}

export const SHOWCASE_TEMPLATES: ShowcaseTemplate[] = [
    {
        id: "tpl-saas-pnl",
        kind: "sheet",
        category: "시트 & 칸반",
        title: "SaaS 월간 손익·마진 시트",
        summary: "구독 플랜별 단가·고객 수·원가를 입력하면 SUMPRODUCT와 조건부 서식으로 총매출과 마진을 자동 계산합니다.",
        highlights: ["SUMPRODUCT · AVERAGEIFS 자동 집계", "통화·퍼센트 서식 & 데이터 막대", "목표 달성 여부 드롭다운 검증"],
    },
    {
        id: "tpl-sprint-kanban",
        kind: "sheet",
        category: "시트 & 칸반",
        title: "제품 스프린트 이슈 트래커",
        summary: "기능 개발 작업을 시트로 관리하고 상단 '칸반' 탭으로 전환해 상태별 카드를 드래그해 옮길 수 있습니다.",
        highlights: ["상태 열 드롭다운(대기·진행 중·리뷰·완료)", "그리드 ↔ 칸반 보드 실시간 전환", "우선순위 및 담당자 필터"],
    },
    {
        id: "tpl-prd-spec",
        kind: "doc",
        category: "문서",
        title: "제품 기능 기획서 (PRD)",
        summary: "배경, 목표 지표, 마일스톤 체크리스트, 요구사항 표가 바로 정리된 실무형 기획 문서입니다.",
        highlights: ["H1~H3 목차 자동 구성", "체크리스트 & 콜아웃 박스", "요구사항 표 바로 편집 · DOCX 저장"],
    },
    {
        id: "tpl-meeting-notes",
        kind: "doc",
        category: "문서",
        title: "주간 임원 회의록 (실시간 수치 연동)",
        summary: "매출 시트 셀을 본문에 직접 바인딩해 매주 숫자를 다시 복사하지 않고 최신 실적으로 보고합니다.",
        highlights: ["{{sheet-q4-rev!B5:currency}} 실시간 칩", "결정 사항 및 후속 액션 체크리스트", "변경 추적(Track Changes) 리뷰 지원"],
    },
    {
        id: "tpl-pitch-deck",
        kind: "slide",
        category: "프레젠테이션",
        title: "분기 실적 & 제품 피치 덱",
        summary: "표지, 핵심 지표 표, 실시간 막대 차트가 배치된 발표 자료를 바로 수정하고 PPTX로 저장할 수 있습니다.",
        highlights: ["인라인 편집 표 + 실시간 SVG 차트", "정렬·등간격 가이드 자동 스냅", "발표자 노트 모드 & PPTX 내보내기"],
    },
    {
        id: "tpl-product-roadmap",
        kind: "board",
        category: "화이트보드",
        title: "2026 제품 로드맵 마인드맵",
        summary: "분기별 목표와 핵심 아이디어를 무한 캔버스에 펼치고 클릭 한 번으로 하위 과제를 분기할 수 있습니다.",
        highlights: ["분기별 마인드맵 가지 + 곡선 연결선", "스티커 메모로 아이디어 즉시 추가", "줌 맞춤 & 실시간 공동 편집"],
    },
];

interface ShowcasePageProps {
    onLaunchTemplate: (templateId: TemplateId) => void;
    onOpenDocs: (slug?: string) => void;
    onOpenPlayground: () => void;
    onOpenChangelog: () => void;
    onNavigateHome: () => void;
    onLaunchEditor: (kind: "doc" | "sheet" | "slide" | "board") => void;
}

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

const CATEGORIES = ["전체", "문서", "시트 & 칸반", "프레젠테이션", "화이트보드"] as const;

export default function ShowcasePage({
    onLaunchTemplate,
    onOpenDocs,
    onOpenPlayground,
    onOpenChangelog,
    onNavigateHome,
    onLaunchEditor,
}: ShowcasePageProps) {
    const [activeCat, setActiveCat] = useState<(typeof CATEGORIES)[number]>("전체");
    const items = activeCat === "전체" ? SHOWCASE_TEMPLATES : SHOWCASE_TEMPLATES.filter(t => t.category === activeCat);

    return (
        <div className="site-shell">
            <header className="site-nav">
                <div className="site-nav-inner">
                    <button type="button" className="site-brand docs-brand-btn" onClick={onNavigateHome}>
                        <BrandMark />
                        <span className="site-brand-name">BaroCSS Office</span>
                        <span className="site-version-pill">Templates</span>
                    </button>
                    <nav className="site-nav-links" aria-label="사이트 탐색">
                        <button type="button" className="docs-nav-btn" onClick={onNavigateHome}>홈</button>
                        <button type="button" className="docs-nav-btn" onClick={() => onOpenDocs("getting-started")}>문서</button>
                        <button type="button" className="docs-nav-btn active">템플릿</button>
                        <button type="button" className="docs-nav-btn" onClick={onOpenPlayground}>플레이그라운드</button>
                        <button type="button" className="docs-nav-btn" onClick={onOpenChangelog}>변경 이력</button>
                        <a href="https://github.com/barocss/office" target="_blank" rel="noreferrer">
                            GitHub <ArrowUpRight size={12} />
                        </a>
                    </nav>
                    <div className="site-nav-actions">
                        <button type="button" className="site-btn-primary" onClick={() => onLaunchEditor("doc")}>
                            에디터 열기
                        </button>
                    </div>
                </div>
            </header>

            <main className="site-main" style={{paddingTop: 52, gap: 40}}>
                <section className="site-section-head" style={{maxWidth: 700}}>
                    <span className="site-section-tag">SHOWCASE &amp; TEMPLATES</span>
                    <h1 style={{margin: "0 0 12px", fontSize: 36, fontWeight: 700, letterSpacing: "-0.03em", color: "#09090b"}}>
                        실무 템플릿으로 바로 시작하세요
                    </h1>
                    <p>
                        원하는 템플릿을 클릭하면 실제 편집 가능한 문서·시트·슬라이드·보드가 브라우저에 즉시 열립니다.
                    </p>
                </section>

                <div className="showcase-filters" role="tablist" aria-label="템플릿 분류">
                    {CATEGORIES.map(cat => (
                        <button
                            key={cat}
                            type="button"
                            role="tab"
                            aria-selected={activeCat === cat}
                            className={`showcase-filter-btn ${activeCat === cat ? "active" : ""}`}
                            onClick={() => setActiveCat(cat)}
                        >
                            {cat}
                        </button>
                    ))}
                </div>

                <section className="site-editor-grid">
                    {items.map((tpl, idx) => {
                        const Icon =
                            tpl.kind === "doc"
                                ? FileText
                                : tpl.kind === "sheet"
                                  ? FileSpreadsheet
                                  : tpl.kind === "slide"
                                    ? Presentation
                                    : Workflow;
                        return (
                            <article key={tpl.id} className="site-editor-cell">
                                <div className="site-editor-cell-top">
                                    <span className="site-editor-num">
                                        {String(idx + 1).padStart(2, "0")} · {tpl.category}
                                    </span>
                                    <Icon size={17} strokeWidth={1.6} color="#52525b" />
                                </div>
                                <h3>{tpl.title}</h3>
                                <p>{tpl.summary}</p>
                                <ul>
                                    {tpl.highlights.map(h => (
                                        <li key={h}>
                                            <span className="site-bullet-dash" aria-hidden="true">—</span>
                                            <span>{h}</span>
                                        </li>
                                    ))}
                                </ul>
                                <button
                                    type="button"
                                    className="site-cell-link"
                                    onClick={() => onLaunchTemplate(tpl.id)}
                                >
                                    템플릿 바로 열기 <ArrowRight size={13} />
                                </button>
                            </article>
                        );
                    })}
                </section>
            </main>
        </div>
    );
}
