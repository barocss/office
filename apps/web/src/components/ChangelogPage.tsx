import {ArrowUpRight} from "lucide-react";

interface ChangelogPageProps {
    onOpenDocs: (slug?: string) => void;
    onOpenShowcase: () => void;
    onOpenPlayground: () => void;
    onNavigateHome: () => void;
    onLaunchEditor: (kind: "doc" | "sheet" | "slide" | "board") => void;
}

const RELEASES = [
    {
        version: "1.1.0",
        date: "2026-12-01",
        title: "Sheets 1,000×52 뷰포트 가상 스크롤 캔버스 · 글로벌 KO/EN 언어 전환 · CI & Docker 단일 컨테이너 자가 호스팅",
        items: [
            "Sheets 1,000×52 진정한 뷰포트 가상 스크롤(True Viewport Virtualization): 기존 고정 48×16 캔버스를 1,000행 × 52열(A..AZ) 스티키 뷰포트 캔버스로 업그레이드하여 O(log N) 이진 탐색 히트 테스트, 고정 열/행 헤더, 틀 고정(Row 1 / Col A), 키보드·검색 자동 스크롤 및 ⌘K 500행 대용량 샘플 채우기 지원",
            "글로벌 한국어/영어(KO / EN) 전환: 랜딩 페이지 상단 및 모든 에디터 탑바에 언어 토글을 추가하고 localStorage 및 ?lang=en|ko 쿼리 파라미터로 상태 유지",
            "오픈소스 배포 & 자가 호스팅 완성: BaroCSS Office 1.1 기준으로 루트 README.md 및 packages/sdk/README.md 전면 개편, Push/PR 자동 검증 GitHub Actions CI(.github/workflows/ci.yml), Dockerfile + docker-compose.yml 및 apps/server의 STATIC_DIR SPA 서빙 지원 추가",
        ],
    },
    {
        version: "1.0.0",
        date: "2026-12-01",
        title: "BaroCSS Office 1.0 GA — 서버 실시간 Presence · PPTX 양방향 가져오기 · ⌘K AI 명령 팔레트",
        items: [
            "실제 멀티유저 서버 Presence & 협업 공유 UI: apps/server에 /api/presence/:unitId(GET/POST/SSE) 추가, 동일 브라우저 탭 + 타 기기/브라우저 간 실시간 접속자·커서·셀 표시, 상단 '공유' 팝오버에서 표시 이름 변경·링크 복사·새 탭 동시 편집 지원",
            "DOCX · XLSX · PPTX 3대 오피스 포맷 양방향 완성: 네이티브 OpenXML PPTX 가져오기(pptxBytesToSlideNodes, SlideFacade.importPptxBytes) 추가로 배경·텍스트·도형·네이티브 표·발표자 노트까지 손실 없이 라운드트립",
            "⌘K 통합 AI 명령 팔레트: 에디터 화면을 가리지 않고 ⌘K로 현재 앱에 맞는 AI 요약 콜아웃 삽입, 데이터 막대 시각화, 슬라이드 자동 레이아웃·테마 적용, 마인드맵 자동 정렬·프레임 배치, Context Pack / Claude·Codex MCP 설정 복사를 즉시 실행",
        ],
    },
    {
        version: "0.9.0",
        date: "2026-12-01",
        title: "Docs Writing Flow (마크다운 즉시 변환·[[ 위키링크 자동완성·인라인 칩) & Slides Presenter Pro (발표자 콘솔·테마·PNG/PDF)",
        items: [
            "Docs 마크다운 즉시 입력 규칙(Input Rules): 줄 맨 앞에서 # / ## / ### / - / 1. / [] / > / ``` / --- 입력 후 스페이스바로 즉시 블록 자동 변환",
            "Docs 실시간 [[ 위키링크 자동완성 & 인라인 칩: 본문에 [[를 입력하면 위키 페이지 검색 팝업(↑↓·Enter·새 페이지 즉시 생성)이 열리고, 완료된 [[페이지]]는 클릭 가능한 위키 링크 칩으로 렌더링",
            "Slides 발표자 콘솔(Presenter View): 발표 모드에서 '발표자 보기(P)'로 현재 슬라이드 + 다음 슬라이드 실시간 미리보기 + 경과 타이머·시각 + 글자 크기(A-/A+) 조절 가능한 발표자 노트 분할 화면 제공",
            "Slides 1클릭 디자인 테마 & 내보내기 확장: Classic 리본에도 4종 디자인 테마 피커 및 SlideFacade.applyTheme() 추가, 고해상도 2× PNG 슬라이드 저장 및 PDF 인쇄 버튼 지원",
        ],
    },
    {
        version: "0.8.0",
        date: "2026-12-01",
        title: "Boards Pro v2 (마키 다중 선택·프레임·펜·연결선 라벨·PNG) & Sheets Excel-Grade v2 (테두리·줄바꿈·열 필터·우클릭·바꾸기)",
        items: [
            "Boards Pro v2: 선택(V)/이동(H)/펜(P)/연결선(C) 도구 모드, 빈 캔버스 드래그 마키 다중 선택 및 일괄 이동·정렬·복사/붙여넣기(⌘C/⌘V), 섹션 프레임(내부 카드 함께 이동), 자유 펜 드로잉, 기본 도형(사각형·원·마름모) 및 텍스트 라벨",
            "Boards 인터랙티브 연결선 & 내보내기: 연결선 클릭 시 라벨 추가·곡선/직선/직각·점선 전환·삭제 미니바, 우클릭 컨텍스트 메뉴, 고해상도 2x PNG 내보내기 추가",
            "Sheets Excel-Grade v2: 셀 테두리(전체·외곽·하단 굵은선·이중 밑줄), 텍스트 줄바꿈(Wrap Text), 소수점 자릿수 조절(.0←/.00→), 찾기 및 바꾸기(⌘H), 셀/행/열 우클릭 컨텍스트 메뉴",
            "Sheets 열별 엑셀 체크박스 필터(▼): 필터 활성화 시 각 열 헤더에서 오름/내림차순 정렬 및 고유값 체크박스 필터링 지원",
        ],
    },
    {
        version: "0.7.0",
        date: "2026-12-01",
        title: "Bases 타임라인(간트) · 항목 상세 드로어, Office Wiki(페이지 트리·백링크) & Claude/Codex 네이티브 MCP",
        items: [
            "Bases 프로젝트 트래커 완성: Sheets 상단 '그리드 | 칸반 | 타임라인' 3종 뷰 전환, 간트 일정 막대(-1일/+1일 시프트), 항목 클릭 시 우측 상세 편집 드로어 추가",
            "Office Wiki: Docs 좌측 패널에 '목차 | 위키' 탭 전환, 계층형 페이지 트리, + 새 페이지 생성, [[위키링크]] 슬래시 삽입 및 실시간 양방향 백링크(Backlinks) 추가",
            "Claude Code · Codex · Cursor 네이티브 MCP 업그레이드: resources/list·read(office://wiki/graph, office://bases/<id>), prompts/list·get(5종 내장 워크플로), 33개 도구(wiki_graph, wiki_create_page, bases_list_records, bases_update_record) 및 1줄 설정 CLI(office setup --client claude|codex --write)",
        ],
    },
    {
        version: "0.6.0",
        date: "2026-12-01",
        title: "라이브 SDK 플레이그라운드, 마인드맵 자동 정렬·미니맵·단축키 & 멀티탭 실시간 Presence",
        items: [
            "라이브 SDK 플레이그라운드(/playground): 브라우저에서 수식 연동, AI Worktree, 플러그인 API, 마인드맵 자동 생성을 즉시 실행하고 SVG·JSON·Lint 결과 확인",
            "Boards 프로 업그레이드: Tab(하위 분기) · Enter(형제 노드) · ⌘D(복제) 단축키, 마인드맵 트리 자동 정렬(BoardFacade.autoLayout), SVG 벡터 내보내기, 우하단 인터랙티브 미니맵 추가",
            "멀티탭 실시간 Presence: 같은 파일을 여러 탭으로 열면 상단 접속자 아바타, Boards 실시간 원격 커서, Sheets 원격 셀 선택 표시가 즉시 동기화",
            "MCP 29번째 도구 board_auto_layout 추가 (AI 에이전트도 마인드맵 트리를 1클릭 정리 가능)",
        ],
    },
    {
        version: "0.5.0",
        date: "2026-12-01",
        title: "멀티페이지 문서 허브, 64개 시트 수식, Docs 슬래시 메뉴 & 28 MCP 도구",
        items: [
            "공식 사이트 멀티페이지 확장: /docs/* (13개 가이드), /showcase (실무 템플릿 6종 즉시 실행), /changelog",
            "Sheets 수식 엔진 64개 함수 확장 (XLOOKUP, IFS, SWITCH, SUMPRODUCT, COUNTIFS, AVERAGEIFS, TEXTJOIN, DATE/YEAR/MONTH/DAY 등)",
            "Sheets 열 자동 정렬(오름/내림차순), 빠른 셀 검색(⌘F), 셀 메모 편집 팝오버 추가",
            "Docs 슬래시 명령 메뉴(/) 및 하단 실시간 글자·단어·블록 수 상태바 추가",
            "MCP 서버 및 Stdio CLI 28개 도구 확장 (Boards 스티커·마인드맵·연결선, 시트 유효성 설정, 플러그인 조회)",
        ],
    },
    {
        version: "0.4.0",
        date: "2026-12-01",
        title: "플러그인 확장 API (office.use), Boards 무한 화이트보드 & GitHub Pages 배포",
        items: [
            "OfficeSDK 플러그인 훅(office.use): 커스텀 시트 수식, 사내 Lint 규칙, 커스텀 AI 도구 등록 지원",
            "Boards 무한 캔버스 화이트보드 & 마인드맵(/board/:id): 도트 그리드 팬/줌, 스티커 메모, 충돌 회피 하위 분기, 자석 베지어 연결선",
            "GitHub Pages 공식 사이트 자동 배포 워크플로(.github/workflows/deploy-site.yml) 및 SPA 라우팅 지원",
        ],
    },
    {
        version: "0.3.0",
        date: "2026-12-01",
        title: "데이터 유효성 검사, Named Ranges, Bases 칸반 뷰 & Agent Skills CLI",
        items: [
            "Sheets 데이터 유효성 검사(드롭다운 목록·체크박스·숫자 범위) 및 위반 셀 삼각형 표시 + Lint 연동",
            "Named Ranges & Fluent SheetRangeFacade API 추가",
            "Sheets 상단 '그리드 | 칸반' 전환 스위치로 실시간 Bases 칸반 보드 구현",
            "포터블 Agent Skill(SKILL.md) 번들 및 npx @barocss/office-sdk skill install CLI 추가",
        ],
    },
    {
        version: "0.2.0",
        date: "2026-11-30",
        title: "Docs·Sheets·Slides 개별 에디터 심화 업그레이드 & 공식 랜딩 사이트",
        items: [
            "Docs: 블록 거터 핸들(+ / ⋮⋮), 드래그 순서 변경, 건별 Track Changes 수락/거절, 인라인 링크 팝오버, 코드 복사 헤더",
            "Sheets: 다중 시트 교차 수식, SPARKLINE(), 클릭/드래그 수식 빌더, 6색 참조 하이라이트, 행/열 고정",
            "Slides: 네이티브 인라인 편집 표(table) + PPTX 표 내보내기, 실시간 SVG 차트, 등간격(px) 가이드, 발표자 노트 모드",
        ],
    },
    {
        version: "0.1.0",
        date: "2026-11-29",
        title: "BaroCSS Office 초기 공개 릴리스 (7개 npm 패키지 OIDC 배포)",
        items: [
            "단일 @barocss/doc-sync CRDT 엔진 기반 Docs · Sheets · Slides 통합 아키텍처 구축",
            "AI Worktree 격리 초안·3-Way 충돌 감지·헤드리스 SVG 시각 프리뷰·문서 간 라이브 바인딩 출시",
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

export default function ChangelogPage({
    onOpenDocs,
    onOpenShowcase,
    onOpenPlayground,
    onNavigateHome,
    onLaunchEditor,
}: ChangelogPageProps) {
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
                        <button type="button" className="docs-nav-btn" onClick={onNavigateHome}>홈</button>
                        <button type="button" className="docs-nav-btn" onClick={() => onOpenDocs("getting-started")}>문서</button>
                        <button type="button" className="docs-nav-btn" onClick={onOpenShowcase}>템플릿</button>
                        <button type="button" className="docs-nav-btn" onClick={onOpenPlayground}>플레이그라운드</button>
                        <button type="button" className="docs-nav-btn active">변경 이력</button>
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

            <main className="site-main" style={{paddingTop: 52, gap: 40, maxWidth: 860}}>
                <section className="site-section-head">
                    <span className="site-section-tag">CHANGELOG</span>
                    <h1 style={{margin: "0 0 12px", fontSize: 36, fontWeight: 700, letterSpacing: "-0.03em", color: "#09090b"}}>
                        릴리스 변경 이력
                    </h1>
                    <p>BaroCSS Office 7개 npm 패키지와 웹 에디터의 주요 업데이트 내역입니다.</p>
                </section>

                <div className="changelog-list">
                    {RELEASES.map(rel => (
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
                                    GitHub Release <ArrowUpRight size={12} />
                                </a>
                            </div>
                            <div className="changelog-body">
                                <h2>{rel.title}</h2>
                                <ul>
                                    {rel.items.map(item => (
                                        <li key={item}>
                                            <span className="site-bullet-dash" aria-hidden="true">—</span>
                                            <span>{item}</span>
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
