import {useState} from "react";
import {ArrowUpRight, Globe} from "lucide-react";
import {renderRichText} from "./DocsVisuals.tsx";
import {useLocale} from "../lib/i18n.ts";

interface ChangelogPageProps {
    onOpenDocs: (slug?: string) => void;
    onOpenShowcase: () => void;
    onOpenPlayground: () => void;
    onNavigateHome: () => void;
    onLaunchEditor: (kind: "doc" | "sheet" | "slide" | "board") => void;
}

type ChangeTag = "Feat" | "Perf" | "MCP" | "Infra";
type ChangeFilter = "all" | "editor" | "mcp" | "infra";

interface ReleaseEntry {
    version: string;
    date: string;
    title: string;
    changes: Array<{tag: ChangeTag; group: Exclude<ChangeFilter, "all">; text: string}>;
}

const RELEASES: ReleaseEntry[] = [
    {
        version: "1.1.0",
        date: "2026-12-01",
        title: "Sheets 1,000×52 가상 스크롤 · KO/EN 전환 · Docker 자가 호스팅",
        changes: [
            {tag: "Perf", group: "editor", text: "Sheets 캔버스를 `1,000 × 52 (A..AZ)` 뷰포트 가상 스크롤로 재설계 (`O(log N)` 이진 탐색 히트 테스트, 스티키 헤더, 틀 고정)."},
            {tag: "Feat", group: "editor", text: "랜딩·문서·에디터 전역 `KO / EN` 언어 전환 (`localStorage` 및 `?lang=en|ko` 지원) 및 `⌘K` 500행 대용량 데모 데이터 추가."},
            {tag: "Infra", group: "infra", text: "`Dockerfile`, `docker-compose.yml`, `STATIC_DIR` SPA 정적 서빙, 그리고 Push/PR 자동 검증 `.github/workflows/ci.yml` 추가."},
        ],
    },
    {
        version: "1.0.0",
        date: "2026-12-01",
        title: "1.0 GA — 서버 실시간 Presence · PPTX 가져오기 · ⌘K AI 명령 팔레트",
        changes: [
            {tag: "Feat", group: "infra", text: "`/api/presence/:unitId` (GET/POST/SSE) 서버 엔드포인트와 상단 **공유** 팝오버(표시 이름 변경, 링크 복사, 새 탭 동시 편집) 출시."},
            {tag: "Feat", group: "editor", text: "네이티브 OpenXML PPTX 가져오기(`pptxBytesToSlideNodes`, `SlideFacade.importPptxBytes`)로 DOCX·XLSX·PPTX 3대 포맷 양방향 완성."},
            {tag: "MCP", group: "mcp", text: "`⌘K` 통합 AI 명령 팔레트 — 컨텍스트 요약 콜아웃, 데이터 막대, 테마 적용, 마인드맵 정렬, Context Pack 및 MCP 설정 1클릭 복사."},
        ],
    },
    {
        version: "0.9.0",
        date: "2026-12-01",
        title: "Docs 마크다운 입력 규칙 · [[ 위키 자동완성 · Slides 발표자 콘솔",
        changes: [
            {tag: "Feat", group: "editor", text: "Docs 마크다운 즉시 변환(`#`, `##`, `-`, `1.`, `[]`, `>`, `` ``` ``, `---`) 및 실시간 `[[` 위키링크 자동완성·인라인 칩 구현."},
            {tag: "Feat", group: "editor", text: "Slides 분할 발표자 콘솔(`P` 키: 다음 슬라이드 미리보기, 경과 타이머, `A-`/`A+` 발표자 노트) 및 4종 테마·2× PNG·PDF 인쇄 지원."},
        ],
    },
    {
        version: "0.8.0",
        date: "2026-12-01",
        title: "Boards Pro v2 · Sheets 엑셀급 서식 & 열별 체크박스 필터",
        changes: [
            {tag: "Feat", group: "editor", text: "Boards 도구 모드(`V`/`H`/`P`/`C`), 마키 다중 선택, 섹션 프레임, 자유 펜 드로잉, 인터랙티브 연결선 라벨 및 2× PNG 내보내기."},
            {tag: "Feat", group: "editor", text: "Sheets 테두리·줄바꿈(Wrap)·소수점 자릿수(`.0←`/`.00→`), 열별 체크박스 필터(`▼`), 찾기/바꾸기(`⌘H`), 13종 우클릭 메뉴."},
        ],
    },
    {
        version: "0.7.0",
        date: "2026-12-01",
        title: "Bases 타임라인(간트) · Office Wiki · Claude/Codex 33-Tool MCP",
        changes: [
            {tag: "Feat", group: "editor", text: "Sheets `그리드 | 칸반 | 타임라인` 3중 뷰 전환, 간트 일정 시프트(`±1일`), 우측 레코드 상세 편집 드로어 추가."},
            {tag: "Feat", group: "editor", text: "Docs `목차 | 위키` 사이드 패널, 계층형 페이지 트리, 실시간 양방향 백링크(`office.wikiGraph()`) 추가."},
            {tag: "MCP", group: "mcp", text: "MCP 33개 도구, 4종 Resources(`office://wiki/graph`, `office://bases/<id>`), 5종 Prompts 및 `office setup --client claude|codex` CLI."},
        ],
    },
    {
        version: "0.6.0",
        date: "2026-12-01",
        title: "라이브 SDK 플레이그라운드 · 마인드맵 Auto-Layout · 멀티탭 Presence",
        changes: [
            {tag: "Feat", group: "infra", text: "브라우저 내 실시간 SDK 실행 환경(`/playground`)과 SVG·JSON·Lint 즉시 검증 뷰어 출시."},
            {tag: "Feat", group: "editor", text: "Boards `Tab`/`Enter`/`⌘D` 단축키, `BoardFacade.autoLayout()` 트리 정렬, SVG 내보내기, 미니맵, 멀티탭 원격 커서 동기화."},
        ],
    },
    {
        version: "0.5.0",
        date: "2026-12-01",
        title: "64개 수식 엔진 · 멀티페이지 문서 허브 · 28 MCP 도구",
        changes: [
            {tag: "Feat", group: "editor", text: "`XLOOKUP`, `IFS`, `SWITCH`, `SUMPRODUCT`, `COUNTIFS`, `AVERAGEIFS`, `TEXTJOIN`, 날짜 함수 등 64개 수식 확장."},
            {tag: "Infra", group: "infra", text: "`/docs/*` 문서 허브, `/showcase` 실무 템플릿, `/changelog` 페이지 및 Docs 슬래시(`/`) 메뉴 추가."},
        ],
    },
    {
        version: "0.4.0",
        date: "2026-12-01",
        title: "플러그인 API (office.use) · Boards 무한 화이트보드 · Pages 배포",
        changes: [
            {tag: "Feat", group: "mcp", text: "`office.use(plugin)` 훅으로 커스텀 시트 수식, 사내 Lint 룰, 커스텀 MCP 도구 확장 지원."},
            {tag: "Feat", group: "editor", text: "무한 화이트보드 & 마인드맵(`/board/:id`) 및 GitHub Pages 자동 배포(`.github/workflows/deploy-site.yml`) 구축."},
        ],
    },
    {
        version: "0.3.0",
        date: "2026-12-01",
        title: "데이터 유효성 검사 · Named Ranges · Bases 칸반 · Agent Skills CLI",
        changes: [
            {tag: "Feat", group: "editor", text: "Sheets 드롭다운·체크박스·숫자 범위 입력 검증, Named Ranges, Fluent `SheetRangeFacade`, 칸반 뷰 전환 추가."},
            {tag: "MCP", group: "mcp", text: "`npx @barocss/office-sdk skill install --target claude|codex|cursor` 공식 SKILL.md 배포 CLI 출시."},
        ],
    },
    {
        version: "0.2.0",
        date: "2026-11-30",
        title: "Docs · Sheets · Slides 코어 에디터 고도화",
        changes: [
            {tag: "Feat", group: "editor", text: "Docs 블록 드래그 재정렬·항목별 Track Changes, Sheets 다중 시트 수식·`SPARKLINE()`, Slides 네이티브 표·SVG 차트·스냅 가이드."},
        ],
    },
    {
        version: "0.1.0",
        date: "2026-11-29",
        title: "BaroCSS Office 초기 공개 릴리스",
        changes: [
            {tag: "Infra", group: "infra", text: "7개 `@barocss/office-*` 패키지 OIDC 배포 — 단일 CRDT 워크스페이스, AI Worktree 격리 병합, Live Bindings, 헤드리스 SVG 프리뷰."},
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

const FILTERS: Array<{id: ChangeFilter; labelKo: string; labelEn: string}> = [
    {id: "all", labelKo: "전체", labelEn: "All"},
    {id: "editor", labelKo: "에디터", labelEn: "Editors"},
    {id: "mcp", labelKo: "AI · MCP", labelEn: "AI & MCP"},
    {id: "infra", labelKo: "인프라 · SDK", labelEn: "Infra & SDK"},
];

export default function ChangelogPage({
    onOpenDocs,
    onOpenShowcase,
    onOpenPlayground,
    onNavigateHome,
    onLaunchEditor,
}: ChangelogPageProps) {
    const {locale, toggleLocale, t} = useLocale();
    const [filter, setFilter] = useState<ChangeFilter>("all");

    const visibleReleases = RELEASES.map(rel => ({
        ...rel,
        changes: filter === "all" ? rel.changes : rel.changes.filter(c => c.group === filter),
    })).filter(rel => rel.changes.length > 0);

    return (
        <div className="site-shell">
            <header className="site-nav">
                <div className="site-nav-inner">
                    <button type="button" className="site-brand docs-brand-btn" onClick={onNavigateHome}>
                        <BrandMark />
                        <span className="site-brand-name">BaroCSS Office</span>
                        <span className="site-version-pill">Changelog</span>
                    </button>
                    <nav className="site-nav-links" aria-label="사이트 탐색">
                        <button type="button" className="docs-nav-btn" onClick={onNavigateHome}>{t("홈", "Home")}</button>
                        <button type="button" className="docs-nav-btn" onClick={() => onOpenDocs("getting-started")}>{t("문서", "Docs")}</button>
                        <button type="button" className="docs-nav-btn" onClick={onOpenShowcase}>{t("템플릿", "Templates")}</button>
                        <button type="button" className="docs-nav-btn" onClick={onOpenPlayground}>{t("플레이그라운드", "Playground")}</button>
                        <button type="button" className="docs-nav-btn active">{t("변경 이력", "Changelog")}</button>
                        <a href="https://github.com/barocss/office" target="_blank" rel="noreferrer">
                            GitHub <ArrowUpRight size={12} />
                        </a>
                    </nav>
                    <div className="site-nav-actions">
                        <button
                            type="button"
                            className="site-btn-ghost"
                            onClick={toggleLocale}
                            style={{display: "inline-flex", alignItems: "center", gap: 5}}
                        >
                            <Globe size={13} />
                            <span>{locale === "ko" ? "EN" : "한국어"}</span>
                        </button>
                        <button type="button" className="site-btn-primary" onClick={() => onLaunchEditor("doc")}>
                            {t("에디터 열기", "Launch App")}
                        </button>
                    </div>
                </div>
            </header>

            <main className="site-main" style={{paddingTop: 52, gap: 32, maxWidth: 880}}>
                <section className="site-section-head">
                    <span className="site-section-tag">CHANGELOG · SEMVER</span>
                    <h1 style={{margin: "0 0 10px", fontSize: 36, fontWeight: 700, letterSpacing: "-0.03em", color: "#09090b"}}>
                        {t("릴리스 변경 이력", "Release Changelog")}
                    </h1>
                    <p>
                        {t(
                            "7개 @barocss/office-* npm 패키지와 웹 에디터의 버전별 주요 변경 내역.",
                            "Versioned releases across all 7 @barocss/office-* npm packages and the web workspace.",
                        )}
                    </p>
                </section>

                <div className="showcase-filters" role="tablist" aria-label="변경 이력 필터">
                    {FILTERS.map(f => (
                        <button
                            key={f.id}
                            type="button"
                            role="tab"
                            aria-selected={filter === f.id}
                            className={`showcase-filter-btn ${filter === f.id ? "active" : ""}`}
                            onClick={() => setFilter(f.id)}
                        >
                            {locale === "en" ? f.labelEn : f.labelKo}
                        </button>
                    ))}
                </div>

                <div className="changelog-list">
                    {visibleReleases.map(rel => (
                        <article key={rel.version} className="changelog-entry">
                            <div className="changelog-meta">
                                <span className="site-mono-tag">v{rel.version}</span>
                                <time>{rel.date}</time>
                                <a
                                    href={`https://github.com/barocss/office/releases/tag/%40barocss%2Foffice-sdk%40${rel.version}`}
                                    target="_blank"
                                    rel="noreferrer"
                                    className="changelog-gh-link"
                                >
                                    Release <ArrowUpRight size={12} />
                                </a>
                            </div>
                            <div className="changelog-body">
                                <h2>{rel.title}</h2>
                                <ul className="changelog-items">
                                    {rel.changes.map((c, idx) => (
                                        <li key={idx}>
                                            <span className={`changelog-tag tag-${c.tag.toLowerCase()}`}>{c.tag}</span>
                                            <span>{renderRichText(c.text)}</span>
                                        </li>
                                    ))}
                                </ul>
                            </div>
                        </article>
                    ))}
                </div>
            </main>
        </div>
    );
}
