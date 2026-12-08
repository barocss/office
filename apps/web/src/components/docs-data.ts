import type {AppLocale} from "../lib/i18n.ts";
import {DOC_GROUPS_EN, DOC_PAGES_EN} from "./docs-data-en.ts";
import {NON_DOC_GROUP_KO, NON_DOC_PAGES_KO} from "./docs-data-non-doc.ts";

export type DocsDiagramId =
    | "architecture"
    | "sync-isolation"
    | "binding-flow"
    | "mcp-topology"
    | "package-graph"
    | "multi-agent-collab";
export type DocsInteractiveId =
    | "unit-inspector"
    | "binding-sandbox"
    | "multi-agent-sandbox"
    | "design-system-live";

export type DocEditorTarget =
    | "doc"
    | "sheet"
    | "slide"
    | "board"
    | "form"
    | "workflow"
    | "flags"
    | "api"
    | "timeline"
    | "diagram"
    | "dashboard"
    | "design"
    | "issue"
    | "schedule";

export interface DocCodeBlock {
    title?: string;
    lang: "typescript" | "bash" | "json" | "text";
    body: string;
}

export interface DocCodeTab {
    label: string;
    lang: "typescript" | "bash" | "json" | "text";
    body: string;
}

export interface DocSpecCard {
    label: string;
    title: string;
    meta?: string;
    body: string;
}

export interface DocStepItem {
    title: string;
    body: string;
    code?: DocCodeBlock;
}

export interface DocApiItem {
    signature: string;
    returns?: string;
    summary: string;
}

export interface DocShortcutItem {
    keys: string[];
    action: string;
    context?: string;
}

export interface DocSectionBlock {
    id: string;
    heading: string;
    paragraphs?: string[];
    diagram?: {
        id: DocsDiagramId;
        caption?: string;
    };
    interactive?: DocsInteractiveId;
    cards?: DocSpecCard[];
    steps?: DocStepItem[];
    api?: DocApiItem[];
    shortcuts?: DocShortcutItem[];
    bullets?: string[];
    code?: DocCodeBlock;
    codeTabs?: DocCodeTab[];
    table?: {
        headers: string[];
        rows: string[][];
    };
    callout?: {
        tone?: "note" | "tip" | "warning";
        title: string;
        body: string;
    };
}

export interface DocPage {
    slug: string;
    group: string;
    badge: string;
    title: string;
    description: string;
    editorTarget?: DocEditorTarget;
    sections: DocSectionBlock[];
}

export const DOC_GROUPS = [
    "시작하기",
    "에디터 가이드",
    NON_DOC_GROUP_KO,
    "AI 에이전트 & MCP",
    "SDK & 확장",
] as const;

export const DOC_PAGES: DocPage[] = [
    {
        slug: "getting-started",
        group: "시작하기",
        badge: "Quickstart · Node 22+",
        title: "빠른 시작",
        description: "단일 워크스페이스 인스턴스에 문서·시트·슬라이드를 올리고, 실시간 수치 연동과 MCP 에이전트 연결까지 3단계로 구성합니다.",
        editorTarget: "doc",
        sections: [
            {
                id: "quickstart-steps",
                heading: "3단계 설정",
                steps: [
                    {
                        title: "코어 및 SDK 패키지 설치",
                        body: "브라우저와 Node.js(v22.18+) 모두 동일한 TypeScript 엔트리포인트를 사용합니다. 별도 네이티브 바인딩 없이 바로 실행됩니다.",
                        code: {
                            title: "Terminal",
                            lang: "bash",
                            body: `npm install @barocss/office-core @barocss/office-sdk`,
                        },
                    },
                    {
                        title: "워크스페이스 초기화 및 교차 바인딩 실행",
                        body: "`Workspace` 하나에 `doc`과 `sheet` 유닛을 생성하고, `{{sheet!Cell}}` 토큰을 `syncBindings()`로 동기화합니다.",
                        code: {
                            title: "quickstart.ts",
                            lang: "typescript",
                            body: `import { Workspace } from "@barocss/office-core";
import { createOffice } from "@barocss/office-sdk";

const ws = new Workspace({ actor: "alice" });
ws.createUnit({ id: "doc-q4", kind: "doc", title: "Q4 보고서" });
ws.createUnit({ id: "sheet-q4", kind: "sheet", title: "Q4 매출" });

const office = createOffice(ws);

office.sheet("sheet-q4").setTable("A1", ["제품", "매출"], [
  ["Docs", 48_000_000],
  ["Sheets", 35_000_000],
  ["합계", "=SUM(B2:B3)"],
]);

office.doc("doc-q4").appendSection({
  heading: "Q4 실적 요약",
  body: "분기 총 매출: {{sheet-q4!B4:currency}}",
});

office.syncBindings();
console.log(office.doc("doc-q4").readText());`,
                        },
                    },
                    {
                        title: "AI 클라이언트 연결 또는 자가 호스팅",
                        body: "로컬 JSON 파일 기반 MCP 서버로 Claude·Codex를 바로 연결하거나, Docker 컨테이너 하나로 웹 에디터와 협업 서버를 함께 띄울 수 있습니다.",
                    },
                ],
                codeTabs: [
                    {
                        label: "Claude Code",
                        lang: "bash",
                        body: `# .mcp.json 자동 생성 (43 Tools · 4 Resources · 5 Prompts)
npx @barocss/office-sdk setup --client claude --write`,
                    },
                    {
                        label: "OpenAI Codex",
                        lang: "bash",
                        body: `# .codex/config.toml 자동 생성
npx @barocss/office-sdk setup --client codex --write`,
                    },
                    {
                        label: "Cursor",
                        lang: "bash",
                        body: `# .cursor/mcp.json 자동 생성
npx @barocss/office-sdk setup --client cursor --write`,
                    },
                    {
                        label: "Docker 자가 호스팅",
                        lang: "bash",
                        body: `# 포트 5420에서 웹 에디터 + HTTP/SSE 협업 + /api/mcp 통합 실행
docker compose up -d`,
                    },
                ],
            },
            {
                id: "runtime-requirements",
                heading: "런타임 요구 사항",
                cards: [
                    {
                        label: "NODE.JS",
                        title: "v22.18 이상 (ESM)",
                        meta: "Zero native deps",
                        body: "순수 TypeScript/ESM 번들로 배포됩니다. `node --test` 및 `NodeNext` 타입 해상도를 기본 검증합니다.",
                    },
                    {
                        label: "BROWSER",
                        title: "Canvas 2D + LocalStorage",
                        meta: "Offline-first",
                        body: "별도 백엔드 없이 브라우저 탭 간 `BroadcastChannel` 및 `LocalStorage`로 즉시 실행됩니다.",
                    },
                ],
            },
        ],
    },
    {
        slug: "concepts",
        group: "시작하기",
        badge: "Core Architecture",
        title: "핵심 개념",
        description: "단일 CRDT 상태 그래프 위에서 문서·시트·슬라이드·보드가 공존하는 데이터 모델, 동기화 경계, 그리고 실행 취소 격리 규약.",
        sections: [
            {
                id: "architecture-overview",
                heading: "워크스페이스 토폴로지",
                paragraphs: [
                    "`Workspace`는 하나의 협업 네임스페이스이며, 내부의 개별 파일은 타입이 지정된 `Unit`으로 관리됩니다. 모든 유닛이 동일한 메모리 그래프에 공존하기 때문에 시트 셀 참조(`{{sheet!B5}}`), 위키 백링크(`[[페이지]]`), 전체 검색이 파일 경계를 넘어 결정론적으로 동작합니다.",
                ],
                diagram: {
                    id: "architecture",
                    caption: "단일 Workspace 네임스페이스 내부의 5개 앱 계층(Docs/Sheets/Slides/Boards/Forms)과 멀티 에이전트 코디네이터·전송 어댑터",
                },
                cards: [
                    {
                        label: "CONTAINER",
                        title: "Workspace",
                        meta: "actor · storage · hub",
                        body: "유닛 생명주기(`createUnit`, `openUnit`), 영속 스냅샷(`saveLocal`), 그리고 액터 컨텍스트를 소유하는 최상위 컨테이너.",
                    },
                    {
                        label: "DOCUMENT",
                        title: "Unit",
                        meta: "doc | sheet | slide",
                        body: "고유 `id`와 CRDT 시퀀스 번호를 가진 독립 편집 단위. 보드는 확장 캔버스 노드를 포함한 `doc` 유닛으로 저장됩니다.",
                    },
                    {
                        label: "IDENTITY",
                        title: "Actor & Undo Stack",
                        meta: "per-actor isolation",
                        body: "모든 편집 연산은 `actor` ID로 태깅됩니다. 원격 피어나 AI 에이전트의 변경이 들어와도 로컬 사용자의 [kbd:⌘Z] 스택을 오염시키지 않습니다.",
                    },
                    {
                        label: "CONSISTENCY",
                        title: "Revision Base",
                        meta: "optimistic CAS",
                        body: "AI 초안(Worktree)과 수정 제안은 생성 시점의 `revisionBase`를 기록하며, 병합 시 동일 영역 충돌을 감지해 덮어쓰기를 차단합니다.",
                    },
                ],
            },
            {
                id: "unit-matrix",
                heading: "유닛 종류별 데이터 모델과 I/O 규격",
                interactive: "unit-inspector",
                table: {
                    headers: ["유닛", "코어 모델", "렌더링 / 뷰", "양방향 I/O 포맷"],
                    rows: [
                        ["Docs & Wiki", "`DocUnit` (블록 트리 + 인라인 마크)", "Native DOM · A4 페이지 분할 · 위키 트리", "DOCX (OpenXML), Markdown, HTML"],
                        ["Sheets & Bases", "`SheetUnit` (희소 셀 + 구조 연산)", "1,000×52 가상 Canvas 2D · 칸반 · 간트", "XLSX (OpenXML), CSV, JSON"],
                        ["Slides", "`DocUnit` (슬라이드 프레임 + 도형/표/차트)", "절대 좌표 캔버스 · 분할 발표자 콘솔", "PPTX (OpenXML), 2× PNG, PDF, SVG"],
                        ["Boards", "`DocUnit` (프레임·스티커·펜·연결선)", "무한 줌/팬 캔버스 · 마인드맵 트리", "SVG 벡터, 2× PNG, JSON"],
                        ["Forms", "`OFFICE_FORM_SCHEMA` (`form-field` CRDT) → `SheetUnit`", "빌더 · 조건부 분기 · `?mode=fill` · 차트 분석", "연결 시트 자동 적재 · CSV · Live Bindings"],
                    ],
                },
            },
            {
                id: "sync-modes",
                heading: "영속화 및 동기화 경계",
                paragraphs: [
                    "같은 `Workspace` API가 실행 환경에 따라 로컬 단독 모드와 실시간 서버 모드를 투명하게 전환합니다. 프로토콜 레벨에서 작업 로그(JSONL)와 SSE 스트림을 분리해 재시작 후에도 결정론적으로 상태를 복원합니다.",
                ],
                table: {
                    headers: ["모드", "전송 계층", "영속 저장소", "적합한 시나리오"],
                    rows: [
                        ["Local (Browser)", "`BroadcastChannel` (동일 오리진 멀티탭)", "`BrowserLocalStorageAdapter`", "로그인 없는 즉시 체험 · 오프라인 초안"],
                        ["Live Server", "HTTP POST + SSE (`/api/docs`, `/api/sheets`, `/api/presence`, `/api/collab`)", "JSONL Append-Only 로그 + `collab-state.json`", "팀 실시간 협업 · 멀티 에이전트 Lease 브로드캐스트"],
                        ["Headless MCP", "Stdio JSON-RPC 2.0 또는 `/api/mcp`", "단일 JSON 파일 (`--file workspace.json`)", "Claude Code · Codex · CI 자동화 파이프라인"],
                    ],
                },
                callout: {
                    tone: "note",
                    title: "실행 취소(Undo) 경계 보장",
                    body: "AI Worktree 병합이나 원격 피어의 SSE 패치는 별도 액터 트랜잭션으로 적용됩니다. 사용자가 [kbd:⌘Z]를 누르면 원격 변경은 유지한 채 본인의 직전 편집만 정확히 되돌립니다.",
                },
            },
        ],
    },
    {
        slug: "design-system",
        group: "시작하기",
        badge: "Design System · v1",
        title: "디자인 시스템 (Design System v1)",
        description: "Swiss-Minimal Neutral Zinc 팔레트, Light/Dark 이중 테마 토큰(`--ds-*`), 9개 공유 프리미티브, 그리고 Single-Line Topbar 불변 규칙.",
        editorTarget: "doc",
        sections: [
            {
                id: "ds-overview",
                heading: "BaroCSS Office Design System v1 개요",
                paragraphs: [
                    "BaroCSS Office Design System v1은 **Swiss-Minimal Neutral Zinc** 스케일을 기반으로 문서·시트·슬라이드·보드·폼·데이터베이스·노트북·Spec Studio Pro 8개 앱 전반에 동일한 밀도, 대비, 상호작용 질서를 제공합니다. 단일 진실 원천인 `apps/web/src/ui/tokens.css`와 9개의 공유 프리미티브(`apps/web/src/ui/primitives.tsx`)만으로 모든 에디터 크롬을 구성합니다.",
                ],
                cards: [
                    {
                        label: "PALETTE",
                        title: "Swiss-Minimal Neutral Zinc",
                        meta: "Light & Dark",
                        body: "`#fafafa`–`#09090b` 무채색 계층 위에 `[data-theme=\"dark\"]`(Zinc 950)를 1:1 매핑하여 콘텐츠가 화면의 주인공이 되게 합니다.",
                    },
                    {
                        label: "ZERO COLOR CLUTTER",
                        title: "절제된 시맨틱 컬러",
                        meta: "success · warn · danger",
                        body: "그라데이션과 장식색을 금지합니다. 유채색은 6px 상태 점(`ds-dot`), 얇은 상태 배지, 경고/삭제 액션에만 제한적으로 사용합니다.",
                    },
                    {
                        label: "PRIMITIVES",
                        title: "9개 공유 UI 프리미티브",
                        meta: "apps/web/src/ui",
                        body: "`Button`, `IconButton`, `Badge`, `SegmentedControl`, `Toolbar`, `ToolbarDivider`, `DropdownMenu`, `Select`, `Input`으로 모든 상단바와 인스펙터를 조립합니다.",
                    },
                    {
                        label: "INVARIANT",
                        title: "Single-Line Topbar 규칙",
                        meta: "46px / 42px · nowrap",
                        body: "모든 툴바는 줄바꿈 없이 한 줄(`white-space: nowrap`)을 유지하며, 화면당 Primary CTA는 정확히 1개만 허용하고 보조 액션은 `DropdownMenu`로 접습니다.",
                    },
                ],
            },
            {
                id: "ds-live-preview",
                heading: "라이브 토큰 & 프리미티브 미리보기",
                paragraphs: [
                    "아래 샌드박스에서 **Light / Dark** 테마를 즉시 전환하며 실제 `apps/web/src/ui/index.tsx` 프리미티브와 `--ds-*` 색상 토큰, 버튼 위계, 그리고 42px 단일 행 툴바 표본을 직접 조작할 수 있습니다.",
                ],
                interactive: "design-system-live",
            },
            {
                id: "ds-tokens",
                heading: "핵심 디자인 토큰 레퍼런스 (`--ds-*`)",
                paragraphs: [
                    "모든 컴포넌트와 스타일시트는 하드코딩된 hex 대신 `--ds-*` CSS 변수를 참조합니다. `:root[data-theme=\"dark\"]`가 적용되면 전체 표면·테두리·텍스트·그림자 스케일이 자동으로 반전됩니다.",
                ],
                table: {
                    headers: ["토큰", "Light 값", "Dark 값 (`[data-theme=\"dark\"]`)", "사용 규칙"],
                    rows: [
                        ["`--ds-bg-canvas`", "`#fafafa`", "`#09090b`", "앱 최상위 캔버스 및 사이드 레일 배경"],
                        ["`--ds-bg-surface`", "`#ffffff`", "`#111113`", "에디터 상단바, 카드, 버튼 기본 표면"],
                        ["`--ds-bg-subtle`", "`#f4f4f5`", "`#18181b`", "SegmentedControl 트랙, 배지, 활성 상태 배경"],
                        ["`--ds-bg-hover` / `--ds-bg-active`", "`#f4f4f5` / `#e4e4e7`", "`#27272a` / `#3f3f46`", "인터랙티브 버튼·메뉴 항목 호버 및 눌림 상태"],
                        ["`--ds-border` / `--ds-border-strong`", "`#e4e4e7` / `#d4d4d8`", "`#27272a` / `#3f3f46`", "1px hairline 구분선 및 호버 강조 테두리"],
                        ["`--ds-border-focus`", "`#18181b`", "`#fafafa`", "키보드 `:focus-visible` 2px 아웃라인 및 입력 포커스"],
                        ["`--ds-text` / `--ds-text-secondary`", "`#09090b` / `#3f3f46`", "`#fafafa` / `#d4d4d8`", "본문·제목 기본 잉크 및 보조 라벨"],
                        ["`--ds-text-muted` / `--ds-text-faint`", "`#71717a` / `#a1a1aa`", "`#a1a1aa` / `#71717a`", "단축키 힌트, 메타데이터, 비활성 캡션"],
                        ["`--ds-primary` / `--ds-primary-fg`", "`#18181b` / `#ffffff`", "`#fafafa` / `#09090b`", "단일 Primary CTA 전용 고대비 모노크롬 액션"],
                        ["`--ds-success` / `--ds-success-bg`", "`#15803d` / `#f0fdf4`", "`#4ade80` / `rgba(34,197,94,0.14)`", "동기화 완료·통과 상태 점 및 배지 전용"],
                        ["`--ds-warn` / `--ds-warn-bg`", "`#a16207` / `#fefce8`", "`#facc15` / `rgba(234,179,8,0.14)`", "바인딩 드리프트(`stale`)·리뷰 대기 경고 전용"],
                        ["`--ds-danger` / `--ds-danger-bg`", "`#b91c1c` / `#fef2f2`", "`#f87171` / `rgba(239,68,68,0.14)`", "삭제·충돌(409 Conflict)·파괴적 메뉴 항목 전용"],
                        ["`--ds-info` / `--ds-info-bg`", "`#1d4ed8` / `#eff6ff`", "`#60a5fa` / `rgba(59,130,246,0.14)`", "정보성 안내 배너 및 보조 힌트"],
                        ["`--ds-radius-xs / sm / md / lg / pill`", "`4px / 6px / 8px / 12px / 9999px`", "동일", "xs=kbd, sm=버튼·입력, md=카드·팝오버, lg=모달, pill=상태 점 전용"],
                        ["`--ds-h-topbar / subbar / btn-xs / sm / md`", "`46px / 42px / 24px / 28px / 32px`", "동일", "전 앱 공통 수직 리듬 및 컨트롤 밀도 규격"],
                    ],
                },
            },
            {
                id: "ds-components",
                heading: "컴포넌트 인벤토리 (9 Shared Primitives)",
                paragraphs: [
                    "모든 프리미티브는 `apps/web/src/ui/index.tsx`에서 단일 배럴로 export됩니다. 에디터 코드에서 원시 `<button>` 스타일을 중복 작성하지 않고 아래 9개 프리미티브를 조합합니다.",
                ],
                table: {
                    headers: ["컴포넌트", "주요 Props / Variants", "표준 높이 · 반경", "권장 용도"],
                    rows: [
                        ["`Button`", "`variant`: `primary` · `secondary` · `subtle` · `ghost` · `danger`, `size`: `xs` · `sm` · `md`, `active`, `icon`, `rightIcon`", "`24 / 28 / 32px` · `6px`", "모든 텍스트·아이콘 CTA (화면당 `primary` 최대 1개)"],
                        ["`IconButton`", "`size`: `xs` · `sm`, `bordered`, `active`, `dot`: `success` · `warn` · `danger` · `dark`", "`24×24` / `28×28px` · `6px`", "툴바 토글, 인스펙터 열기, 상태 점 포함 아이콘 액션"],
                        ["`Badge`", "`tone`: `neutral` · `dark` · `success` · `warn` · `danger`, `dot`, `mono`", "`22px` · `4px`", "유닛 타입 태그, 동기화 상태, 버전·건수 표기 (`tabular-nums`)"],
                        ["`SegmentedControl`", "`options`, `value`, `onChange`, `fullWidth`, `ariaLabel` (옵션별 `icon`·`badge`·`dot`)", "`24px` item · `8px` track", "모드 전환(편집/분할/미리보기), 테마 토글, 뷰 스위처"],
                        ["`Toolbar`", "`left`, `center`, `right`, `className`, `style`", "`42px` (`--ds-h-subbar`)", "에디터 서브바 및 패널 헤더 — 3-슬롯 단일 행 flex 컨테이너"],
                        ["`ToolbarDivider`", "Props 없음 (`aria-hidden=\"true\"`)", "`1×16px` hairline", "연관 컨트롤 그룹 간 시각적 경계 분리"],
                        ["`DropdownMenu`", "`trigger`, `items` (`label` · `separator` · `item`), `align`: `left` · `right`, `width`", "Popover `8px` radius · `z-index: 9500`", "오버플로 메뉴, 내보내기 목록, 단축키 힌트·체크표시 지원"],
                        ["`Select`", "`value`, `onChange`, `options`, `ghost`, `ariaLabel`, `testId`", "`28px` · `6px`", "글꼴·줌·정렬 등 컴팩트 네이티브 선택기 (커스텀 셰브론 포함)"],
                        ["`Input`", "표준 `InputHTMLAttributes<HTMLInputElement>`", "`32px` (`--ds-h-input`) · `6px`", "검색 필드, 문서 제목, 모달 폼 텍스트 입력"],
                    ],
                },
                code: {
                    title: "EditorSubbar.tsx",
                    lang: "typescript",
                    body: `import { Badge, Button, DropdownMenu, IconButton, Toolbar, ToolbarDivider } from "../ui/index.tsx";
import { MoreHorizontal, Plus, SlidersHorizontal } from "lucide-react";

export function EditorSubbar({ onPublish, onToggleInspector }: Props) {
  return (
    <Toolbar
      left={<><Badge mono>DOC</Badge><strong>Q4 Product Spec</strong><Badge tone="success" dot>Synced</Badge></>}
      right={
        <>
          <IconButton aria-label="Inspector" onClick={onToggleInspector}><SlidersHorizontal size={13} /></IconButton>
          <ToolbarDivider />
          <DropdownMenu
            trigger={({ toggle }) => <IconButton aria-label="More" onClick={toggle}><MoreHorizontal size={14} /></IconButton>}
            items={[{ id: "export", label: "Export DOCX", hint: "⇧⌘E", onSelect: () => {} }]}
          />
          <Button variant="primary" icon={<Plus size={12} />} onClick={onPublish}>Publish</Button>
        </>
      }
    />
  );
}`,
                },
            },
            {
                id: "ds-guardrails",
                heading: "레이아웃 & 반응형 가드레일",
                paragraphs: [
                    "복잡한 오피스 툴바가 좁은 뷰포트에서 두 줄로 깨지거나 시각적 노이즈가 누적되지 않도록 4가지 정량 가드레일을 모든 에디터에 강제합니다.",
                ],
                table: {
                    headers: ["규칙", "수치 / 토큰", "검증 기준"],
                    rows: [
                        ["글로벌 탑바 높이", "`46px` (`--ds-h-topbar`)", "앱 스위처·브레드크럼·협업 상태·테마 토글을 단일 행으로 고정"],
                        ["에디터 서브바 높이", "`42px` (`--ds-h-subbar`)", "모든 `Toolbar`는 `flex-wrap: nowrap`과 `white-space: nowrap` 유지"],
                        ["기본 컨트롤 밀도", "`28px` (`--ds-h-btn-sm`)", "툴바 버튼·셀렉트·아이콘 버튼의 기준 높이 (좁은 패널 `24px`, 폼/모달 `32px`)"],
                        ["반응형 레일 자동 접힘", "`< 960px` 브레이크포인트", "뷰포트 폭이 960px 미만이면 좌·우 인스펙터 레일을 자동으로 접고 오버레이 드로어로 전환"],
                        ["단일 Primary CTA", "표면당 최대 `1`개", "`variant=\"primary\"`는 핵심 완료/생성 액션 1개에만 사용하고 나머지는 `secondary`/`ghost`로 정렬"],
                    ],
                },
                callout: {
                    tone: "tip",
                    title: "Single-Line Topbar Invariant 체크리스트",
                    body: "새 에디터 액션을 추가할 때 툴바에 버튼을 바로 나열하지 말고, 사용 빈도가 낮은 항목(내보내기·버전 기록·고급 설정)을 먼저 `DropdownMenu` 오버플로로 이동해 42px 한 줄 규격과 Zero Color Clutter 원칙을 유지하세요.",
                },
            },
        ],
    },
    {
        slug: "self-hosting",
        group: "시작하기",
        badge: "Self-Hosting · Docker + SQLite",
        title: "셀프 호스팅 가이드",
        description: "단일 `docker compose up -d` 명령으로 이메일 로그인·3단 워크스페이스(개인/팀/회사)·DB 발급 AI 에이전트 MCP 토큰(`bo_live_...`)·SQLite WAL 영속 저장소를 사내 서버에 즉시 배포합니다.",
        sections: [
            {
                id: "docker-quickstart",
                heading: "1-Command Docker 셀프 호스팅",
                paragraphs: [
                    "프로덕션 `Dockerfile`은 Node 24(`node:24-slim`) 멀티 스테이지 빌드로 모든 워크스페이스 패키지를 컴파일하고, 웹 앱을 `VITE_APP_MODE=app npm run build:web`으로 빌드해 셀프 호스팅 컨테이너가 데모 랜딩이 아닌 **완전한 인증형 멀티 워크스페이스 모드**로 즉시 기동되도록 패키징합니다.",
                    "별도의 외부 DB 컨테이너 없이 Node 24 내장 `node:sqlite`(WAL 모드)와 명명된 도커 볼륨(`barocss_office_data:/data`)만으로 협업 데이터·계정·감사 로그를 영속 보관하며, `http://127.0.0.1:5420/api/health` 헬스체크가 기본 내장되어 있습니다.",
                ],
                steps: [
                    {
                        title: "저장소 클론 및 환경 설정 (선택)",
                        body: "기본값이 `docker-compose.yml`에 포함되어 있어 `.env` 없이도 실행되지만, 포트·회원가입 제한·HTTPS 쿠키 옵션을 조정하려면 `.env.example`을 복사해 수정합니다.",
                        code: {
                            title: "Terminal",
                            lang: "bash",
                            body: `git clone https://github.com/barocss/office.git
cd office
cp .env.example .env`,
                        },
                    },
                    {
                        title: "단일 명령으로 빌드 및 백그라운드 기동",
                        body: "`docker compose up -d` 한 줄로 웹 SPA(`STATIC_DIR=/app/apps/web/dist`), 실시간 협업 HTTP/SSE 서버, `/api/mcp` 엔드포인트가 포트 `5420`에서 함께 실행됩니다.",
                        code: {
                            title: "Terminal",
                            lang: "bash",
                            body: `docker compose up -d`,
                        },
                    },
                    {
                        title: "헬스체크 확인 및 웹 접속",
                        body: "컨테이너 상태가 `healthy`가 되면 `http://localhost:5420`에 접속해 초기 관리자 계정을 생성합니다.",
                        code: {
                            title: "Terminal",
                            lang: "bash",
                            body: `curl -fsS http://localhost:5420/api/health
# -> {"ok":true,...}`,
                        },
                    },
                ],
                codeTabs: [
                    {
                        label: "docker-compose.yml",
                        lang: "text",
                        body: `services:
  barocss-office:
    build: .
    image: barocss/office:latest
    ports:
      - "\${PORT:-5420}:5420"
    env_file:
      - path: .env
        required: false
    environment:
      HOST: "0.0.0.0"
      PORT: "5420"
      STATIC_DIR: "/app/apps/web/dist"
      OFFICE_STORAGE: "\${OFFICE_STORAGE:-sqlite}"
      OFFICE_DATA_DIR: "/data"
      OFFICE_AUTH_MODE: "\${OFFICE_AUTH_MODE:-accounts}"
      OFFICE_ALLOW_SIGNUP: "\${OFFICE_ALLOW_SIGNUP:-1}"
      COOKIE_SECURE: "\${COOKIE_SECURE:-0}"
    volumes:
      - barocss_office_data:/data
    restart: unless-stopped

volumes:
  barocss_office_data:`,
                    },
                    {
                        label: ".env (운영 권장)",
                        lang: "bash",
                        body: `PORT=5420
OFFICE_STORAGE=sqlite
OFFICE_DATA_DIR=/data
OFFICE_AUTH_MODE=accounts
# 초기 관리자 계정 생성 완료 후 0으로 전환해 초대 전용으로 잠금
OFFICE_ALLOW_SIGNUP=0
# HTTPS 리버스 프록시(Nginx/Caddy/Traefik) 뒤에서는 반드시 1 설정
COOKIE_SECURE=1`,
                    },
                    {
                        label: "Caddyfile (HTTPS)",
                        lang: "text",
                        body: `office.example.com {
  reverse_proxy 127.0.0.1:5420 {
    flush_interval -1
  }
}`,
                    },
                ],
            },
            {
                id: "first-run-admin",
                heading: "초기 관리자 설정 & 3단 워크스페이스 (개인 · 팀 · 회사)",
                paragraphs: [
                    "`OFFICE_AUTH_MODE=accounts`로 처음 접속하면 이메일 + 비밀번호 회원가입/로그인 화면이 표시됩니다. **가장 먼저 가입하는 계정이 자동으로 인스턴스 관리자(Admin)** 권한을 부여받으며, 세션은 HTTP-only 쿠키로 안전하게 유지됩니다.",
                    "초기 관리자 계정과 팀원 등록이 끝나면 `.env`에서 `OFFICE_ALLOW_SIGNUP=0`으로 변경하고 `docker compose up -d`로 재적용해 외부 임의 가입을 차단할 수 있습니다. 각 사용자는 용도에 따라 3단계 워크스페이스 티어를 자유롭게 생성·전환할 수 있습니다.",
                ],
                cards: [
                    {
                        label: "TIER 1 · PERSONAL",
                        title: "개인 워크스페이스 (Personal)",
                        meta: "빠른 단독 작성 · 즉시 반영",
                        body: "개인 노트·초안·리서치용 공간입니다. AI 에이전트가 Worktree 승인 절차 없이 바로 편집할 수 있으며(`requireWorktreeForAgents: false`), 외부 공유 링크가 기본 허용됩니다.",
                    },
                    {
                        label: "TIER 2 · TEAM",
                        title: "팀 워크스페이스 (Team)",
                        meta: "팀스페이스 · 역할 기반 권한",
                        body: "프로젝트 팀 단위로 팀스페이스와 멤버 역할(`owner`·`admin`·`editor`·`viewer`)을 분리합니다. 문서 등급(`internal` 기본)과 에이전트 편집 정책을 팀 규칙에 맞게 조정할 수 있습니다.",
                    },
                    {
                        label: "TIER 3 · COMPANY",
                        title: "회사 워크스페이스 (Company)",
                        meta: "Worktree PR 강제 · Restricted 차단",
                        body: "전사 보안 거버넌스가 기본 활성화됩니다. AI 에이전트 쓰기는 Worktree PR 승인을 강제(`requireWorktreeForAgents: true`)하고, `restricted` 등급 문서는 에이전트 접근을 완전 차단(`allowAgentAccessRestricted: false`)하며 `orgConstitution`과 스펙 사인오프(`enforceSpecSignoff: true`)를 강제합니다.",
                    },
                ],
                callout: {
                    tone: "tip",
                    title: "초기 설정 완료 체크리스트",
                    body: "1) 첫 관리자 이메일로 회원가입 → 2) 회사/팀 워크스페이스 생성 및 거버넌스 정책 확인 → 3) `.env`에서 `OFFICE_ALLOW_SIGNUP=0` 및 (HTTPS 사용 시) `COOKIE_SECURE=1`로 잠근 뒤 `docker compose up -d`로 재시작하세요.",
                },
            },
            {
                id: "env-reference",
                heading: "환경 변수 레퍼런스",
                paragraphs: [
                    "셀프 호스팅 운영과 향후 클라우드 SaaS 확장을 위해 `.env.example`에 모든 핵심 환경 변수가 정리되어 있습니다.",
                ],
                table: {
                    headers: ["변수명", "기본값", "허용 값 / 설명"],
                    rows: [
                        ["`OFFICE_STORAGE`", "`sqlite`", "`sqlite`(권장, Node 24 내장 WAL DB) 또는 `json`(로컬 경량 개발용). 향후 `postgres` 확장 예정"],
                        ["`OFFICE_DATA_DIR`", "`/data`", "`office.sqlite`, WAL 파일 및 로컬 워크스페이스 데이터가 저장되는 영속 볼륨 경로"],
                        ["`OFFICE_AUTH_MODE`", "`accounts`", "`accounts`(이메일+비밀번호 로그인·HTTP-only 세션·멀티 워크스페이스 RBAC) 또는 `open`(로컬 전용 무인증)"],
                        ["`OFFICE_ALLOW_SIGNUP`", "`1`", "`1`이면 로그인 화면에서 신규 회원가입 허용(첫 가입자=Admin), `0`이면 초대 전용으로 신규 가입 차단"],
                        ["`COOKIE_SECURE`", "`0`", "HTTPS 리버스 프록시 뒤 운영 환경에서는 반드시 `1` 설정(`Secure` 쿠키 강제). 로컬 HTTP 테스트 시에만 `0` 유지"],
                        ["`PORT`", "`5420`", "호스트에 바인딩되는 외부 포트(`${PORT:-5420}:5420`). 컨테이너 내부 포트는 헬스체크 일관성을 위해 `5420` 고정"],
                        ["`OFFICE_API_KEY`", "*(미설정)*", "선택 사항. CI/자동화 스크립트용 정적 Admin Bearer/`x-api-key` 시크릿. 일반 AI 에이전트는 DB 발급 `bo_live_...` 토큰 사용 권장"],
                        ["`DATABASE_URL`", "*(로드맵)*", "향후 멀티 리플리카 Cloud SaaS 전환 시 사용할 PostgreSQL 연결 문자열(`postgresql://...`)"],
                        ["`BLOB_STORAGE`", "`local`", "현재 `local`(`OFFICE_DATA_DIR` 하위 저장). 향후 첨부파일·스냅샷 오프로드용 `s3` / `r2` 오브젝트 스토리지 지원 예정"],
                    ],
                },
                callout: {
                    tone: "warning",
                    title: "HTTPS 및 세션 쿠키 주의사항",
                    body: "외부 도메인에서 HTTPS로 서비스할 때 `COOKIE_SECURE=1`을 설정하고, SSE 실시간 스트림(`/api/events`, `/api/mcp`)이 끊기지 않도록 리버스 프록시에서 버퍼링을 비활성화(`proxy_buffering off` 또는 Caddy `flush_interval -1`)하세요.",
                },
            },
            {
                id: "agent-mcp-tokens",
                heading: "DB 발급 AI 에이전트 MCP 토큰 연결 (`bo_live_...`)",
                paragraphs: [
                    "정적 관리자 키를 공유하는 대신, 각 워크스페이스의 **Settings → Agent Tokens**에서 SQLite DB에 해시 저장되는 스코프 제한 토큰(`bo_live_...`)을 발급하세요. 토큰마다 대상 워크스페이스, 역할(`editor`·`viewer`), MCP 도구셋(`compact`, `sheets,collab` 등)을 지정하고 언제든 즉시 폐기할 수 있습니다.",
                    "발급된 `bo_live_...` 토큰을 Claude Code, OpenAI Codex, Cursor에 등록하면 브라우저의 협업 세션과 실시간으로 동기화되며, 워크스페이스 티어 정책이 서버 레이어에서 강제 적용됩니다.",
                ],
                codeTabs: [
                    {
                        label: "Claude Code (.mcp.json)",
                        lang: "json",
                        body: `{
  "mcpServers": {
    "barocss-office": {
      "type": "http",
      "url": "http://localhost:5420/api/mcp?toolset=compact",
      "headers": {
        "Authorization": "Bearer bo_live_your_scoped_token_here"
      }
    }
  }
}`,
                    },
                    {
                        label: "OpenAI Codex (.codex/config.toml)",
                        lang: "text",
                        body: `[mcp_servers.barocss-office]
url = "http://localhost:5420/api/mcp?toolset=compact"
bearer_token_env_var = "BAROCSS_OFFICE_TOKEN"

# 터미널에서 토큰 export 후 실행:
# export BAROCSS_OFFICE_TOKEN="bo_live_your_scoped_token_here"`,
                    },
                    {
                        label: "Cursor (.cursor/mcp.json)",
                        lang: "json",
                        body: `{
  "mcpServers": {
    "barocss-office": {
      "url": "http://localhost:5420/api/mcp?toolset=compact",
      "headers": {
        "Authorization": "Bearer bo_live_your_scoped_token_here"
      }
    }
  }
}`,
                    },
                    {
                        label: "연결 테스트 (curl)",
                        lang: "bash",
                        body: `curl -fsS -X POST "http://localhost:5420/api/mcp?toolset=compact" \\
  -H "Content-Type: application/json" \\
  -H "Authorization: Bearer bo_live_your_scoped_token_here" \\
  -d '{"jsonrpc":"2.0","id":1,"method":"tools/list","params":{}}'`,
                    },
                ],
                bullets: [
                    "**회사용 Worktree PR 강제 (`requireWorktreeForAgents: true`)**: 회사 워크스페이스에 바인딩된 `bo_live_...` 토큰이 본문·시트·스펙을 수정하려 하면 라이브 문서를 직접 덮어쓰지 않고 격리된 Worktree 초안(PR)으로 라우팅해 사람의 리뷰·병합 승인을 거치도록 강제합니다.",
                    "**Restricted 문서 접근 차단 (`allowAgentAccessRestricted: false`)**: 인사·법무·보안 자격증명 등 `restricted` 등급으로 분류된 유닛은 MCP 검색(`office_search`), 컨텍스트 팩(`office_context_pack`), 직접 읽기 요청에서 모두 필터링·차단됩니다.",
                    "**최소 권한 & 감사 로그**: `viewer` 역할 토큰은 읽기 전용 MCP 도구만 허용되며, 모든 에이전트 호출은 토큰 주체(actor)와 함께 SQLite 감사 로그에 영구 기록됩니다.",
                ],
            },
            {
                id: "backup-and-roadmap",
                heading: "SQLite WAL 백업 & 클라우드 SaaS 확장 로드맵",
                paragraphs: [
                    "셀프 호스팅 서버는 `/data/office.sqlite`를 **SQLite WAL(Write-Ahead Logging)** 모드로 운영합니다. WAL 모드에서는 트랜잭션이 `-wal` 파일에 누적되므로, 실행 중인 컨테이너에서 `office.sqlite`만 단순 복사하면 일관성이 깨질 수 있습니다. Node 24 내장 `node:sqlite`의 `VACUUM INTO` 명령을 사용하면 서비스 중단 없이 단일 정합 스냅샷을 안전하게 백업할 수 있습니다.",
                ],
                code: {
                    title: "SQLite WAL 무중단 백업 & 복원",
                    lang: "bash",
                    body: `# 1) 무중단 온라인 스냅샷 백업 (컨테이너 내부 Node 24 node:sqlite 활용)
mkdir -p ./backups
docker compose exec -T barocss-office node --input-type=module -e "
  import fs from 'node:fs';
  import { DatabaseSync } from 'node:sqlite';
  fs.rmSync('/data/office-backup.sqlite', { force: true });
  const db = new DatabaseSync('/data/office.sqlite');
  db.prepare('VACUUM INTO ?').run('/data/office-backup.sqlite');
  db.close();
"
docker compose cp barocss-office:/data/office-backup.sqlite ./backups/office-$(date +%Y%m%d-%H%M).sqlite

# 2) 복원 시에는 컨테이너를 잠시 중지하고 백업 파일로 교체 (기존 -wal/-shm 제거)
docker compose stop barocss-office
docker compose run --rm -v "$(pwd)/backups:/backups" --entrypoint sh barocss-office -c '
  rm -f /data/office.sqlite-wal /data/office.sqlite-shm &&
  cp /backups/office-20261202-0900.sqlite /data/office.sqlite
'
docker compose start barocss-office`,
                },
                table: {
                    headers: ["단계", "스토리지 / 블롭 구성", "적합 규모 & 특징"],
                    rows: [
                        ["Phase 1 · 현재 셀프 호스팅", "`OFFICE_STORAGE=sqlite` + `BLOB_STORAGE=local` (`/data`)", "단일 노드 Docker 배포, 외부 DB 운영 부담 0, SQLite WAL로 수만 개 유닛 및 팀 동시 협업 처리"],
                        ["Phase 2 · 고가용성 멀티 노드", "`OFFICE_STORAGE=postgres` + `DATABASE_URL=postgresql://...`", "수평 확장 다중 앱 인스턴스, 읽기 복제본, PITR(시점 복구) 및 관리형 RDS/Neon/Cloud SQL 연동"],
                        ["Phase 3 · Cloud SaaS 스토리지", "`BLOB_STORAGE=s3` 또는 `r2` (`S3_BUCKET`, `S3_ENDPOINT`)", "대용량 첨부파일·DOCX/XLSX/PPTX 내보내기·CRDT 스냅샷을 AWS S3 또는 Cloudflare R2로 오프로드"],
                    ],
                },
                callout: {
                    tone: "note",
                    title: "무중단 마이그레이션 호환성",
                    body: "`.env.example`에 미리 정의된 `DATABASE_URL`과 `BLOB_STORAGE` 인터페이스는 현재 SQLite 스토어와 동일한 워크스페이스 ID·권한 모델·`bo_live_...` 토큰 계약을 유지하도록 설계되어, 향후 PostgreSQL + S3/R2 클라우드 SaaS 아키텍처로 이전할 때 기존 MCP 클라이언트 설정을 그대로 유지할 수 있습니다.",
                },
            },
        ],
    },
    {
        slug: "ops-runbook",
        group: "시작하기",
        badge: "v3.0.0 · Operations & Security Runbook",
        title: "운영·백업·보안 런북 (Cloud SaaS & Self-Hosting)",
        description: "Docker Compose 셀프 호스팅과 Fly.io + Cloudflare R2 클라우드 SaaS 운영을 위한 환경 변수 사전 검증(`ops:preflight`), SQLite WAL 무중단 백업·시점 복구(Litestream), HTTPS 리버스 프록시 보안 체크리스트, GDPR 및 보안 사고 대응 절차입니다.",
        sections: [
            {
                id: "preflight",
                heading: "1. 배포 전 환경 변수 사전 검증 (ops:preflight)",
                paragraphs: [
                    "프로덕션 배포나 `.env` 변경 전 `npm run ops:preflight`를 실행하면 `COOKIE_SECURE=1`, `TRUST_PROXY=1`, `CORS_ALLOWED_ORIGINS`, Cloudflare R2 필수 엔드포인트(`S3_ENDPOINT`), OAuth 페어, 결제 웹훅 시크릿(`BILLING_WEBHOOK_SECRET`) 누락 여부를 배포 전에 즉시 차단합니다.",
                ],
                code: {
                    title: "프로덕션 환경 변수 사전 검증 실행",
                    lang: "bash",
                    body: `# 현재 셸 환경 검증
npm run ops:preflight

# 특정 .env 파일 검증
node scripts/verify-ops-env.mjs --env-file .env`,
                },
                table: {
                    headers: ["변수", "프로덕션 권장값", "역할"],
                    rows: [
                        ["`OFFICE_STORAGE` / `OFFICE_DATA_DIR`", "`sqlite` / `/data`", "Node 24 내장 `node:sqlite` WAL 영속 저장소"],
                        ["`COOKIE_SECURE` / `TRUST_PROXY`", "`1` / `1`", "HTTPS 전용 세션 쿠키 및 Fly.io·Cloudflare·Nginx IP 신뢰"],
                        ["`CORS_ALLOWED_ORIGINS`", "`https://app.barocss.com`", "엄격한 CORS 허용 목록 + 상태 변경 요청 Origin CSRF 차단"],
                        ["`BLOB_STORAGE`", "`r2` (Cloud) / `local` (Self-host)", "제로 의존성 AWS SigV4 Cloudflare R2 / AWS S3 어댑터"],
                        ["`OAUTH_GOOGLE_*` / `OAUTH_GITHUB_*`", "클라이언트 ID·시크릿", "OAuth 2.0 소셜 로그인 및 자동 계정 연결 (`auth_identities`)"],
                        ["`RESEND_API_KEY` / `BILLING_PROVIDER`", "`re_...` / `polar`", "트랜잭션 이메일(Resend) 및 Polar.sh / Lemon Squeezy MoR 결제·쿼터"],
                    ],
                },
            },
            {
                id: "backup-restore",
                heading: "2. SQLite WAL 무중단 백업 · Litestream PITR 복구",
                paragraphs: [
                    "WAL 모드에서 실행 중인 SQLite 파일을 단순 `cp`로 복사하면 트랜잭션 정합성이 깨질 수 있습니다. Docker 셀프 호스팅에서는 `VACUUM INTO` 온라인 스냅샷을, Fly.io Cloud SaaS에서는 `litestream.yml` 기반 Cloudflare R2 실시간 WAL 스트리밍(RPO < 5초)을 사용합니다.",
                ],
                code: {
                    title: "온라인 백업 및 Litestream 시점 복구(PITR)",
                    lang: "bash",
                    body: `# Docker Compose: 온라인 SQLite 스냅샷 + 로컬 Blob 아카이브
STAMP=$(date +%Y%m%d-%H%M%S)
docker compose exec -T barocss-office node --input-type=module -e "
  import fs from 'node:fs'; import { DatabaseSync } from 'node:sqlite';
  fs.rmSync('/data/office-backup.sqlite', { force: true });
  const db = new DatabaseSync('/data/office.sqlite');
  db.prepare('VACUUM INTO ?').run('/data/office-backup.sqlite');
  db.close();
"
docker compose cp barocss-office:/data/office-backup.sqlite "./backups/office-\${STAMP}.sqlite"

# Fly.io + Cloudflare R2: 특정 시점(PITR) 복원
litestream restore -config /app/litestream.yml \\
  -timestamp 2026-12-08T09:00:00Z \\
  -o /data/office.sqlite /data/office.sqlite`,
                },
            },
            {
                id: "security-incident",
                heading: "3. HTTPS 리버스 프록시 & 보안·GDPR 대응 체크리스트",
                paragraphs: [
                    "Nginx 리버스 프록시에서는 실시간 CRDT SSE 스트림(`/api/docs/:id/stream`, `/api/sheets/:id/stream`)이 버퍼링되지 않도록 반드시 `proxy_buffering off;`와 `proxy_read_timeout 3600s;`를 설정해야 합니다.",
                    "유출된 AI 에이전트 토큰(`bo_live_...`)이나 공개 공유 링크(`/share/:token`)는 설정 모달 또는 `DELETE` API로 즉시 폐기할 수 있으며, 사용자는 `설정 → 계정 & 개인정보`에서 언제든 비밀번호 해시가 제외된 GDPR JSON 아카이브를 다운로드하거나 계정을 영구 삭제할 수 있습니다.",
                ],
                callout: {
                    tone: "tip",
                    title: "전체 런북 원문",
                    body: "저장소 루트의 `docs/OPERATIONS_RUNBOOK.md`와 `docs/DEPLOY_FLYIO.md`에서 Caddy/Nginx 전체 설정, 스키마 마이그레이션 v1→v6 표, 복구 리허설 절차를 그대로 복사해 사용할 수 있습니다.",
                },
            },
        ],
    },
    {
        slug: "editors/docs",
        group: "에디터 가이드",
        badge: "Editor · Docs & Wiki",
        title: "Docs & Wiki",
        description: "마크다운 즉시 입력 규칙, 양방향 위키 링크 그래프, 항목별 변경 추적(Track Changes), 그리고 DOCX OpenXML 라운드트립.",
        editorTarget: "doc",
        sections: [
            {
                id: "input-rules",
                heading: "마크다운 입력 규칙 및 위키 단축키",
                paragraphs: [
                    "줄 시작 지점에서 마크다운 구문 뒤에 [kbd:Space]를 누르면 해당 문단이 즉시 구조화된 CRDT 블록으로 변환됩니다. 본문 어디서나 `[[`를 입력하면 현재 워크스페이스의 모든 위키 페이지를 검색하거나 새 페이지를 생성합니다.",
                ],
                shortcuts: [
                    {keys: ["#", "Space"], action: "제목 1 (`heading1`) 변환 — `##`, `###` 동일", context: "줄 시작"},
                    {keys: ["-", "Space"], action: "글머리 목록 (`bullet`) / `1.` 번호 목록", context: "줄 시작"},
                    {keys: ["[]", "Space"], action: "체크리스트 (`task`) 블록 생성", context: "줄 시작"},
                    {keys: [">", "Space"], action: "인용문 (`quote`) / `` ``` `` 코드 블록 / `---` 구분선", context: "줄 시작"},
                    {keys: ["[["], action: "위키 링크 자동완성 팝업 열기 (`↑↓` 이동, `Enter` 삽입/생성)", context: "본문 어디서나"},
                    {keys: ["/"], action: "슬래시 블록 삽입 메뉴 (표, 콜아웃, 수식, 페이지 나누기)", context: "빈 문단"},
                ],
            },
            {
                id: "wiki-and-track-changes",
                heading: "위키 그래프와 변경 추적",
                cards: [
                    {
                        label: "WIKI GRAPH",
                        title: "페이지 트리 & 실시간 백링크",
                        meta: "office.wikiGraph()",
                        body: "좌측 패널 `목차 | 위키` 탭에서 계층형 트리와 역참조(Backlinks)를 실시간 계산합니다. 존재하지 않는 `[[링크]]`는 깨진 링크로 탐지됩니다.",
                    },
                    {
                        label: "TRACK CHANGES",
                        title: "항목별 수락 / 거절",
                        meta: "review mode",
                        body: "검토 모드에서 삽입(`ins`)·삭제(`del`) 마크가 분리 기록됩니다. 변경 덩어리(Hunk)를 클릭해 개별 수락·거절할 수 있습니다.",
                    },
                    {
                        label: "TABLES",
                        title: "병합 셀 & 열 너비 제어",
                        meta: "colspan · rowspan",
                        body: "표 셀 클릭 시 상단 전용 바가 열리며 [kbd:Tab] 키 셀 이동, 행/열 삽입·삭제, 셀 병합이 DOCX 내보내기까지 그대로 유지됩니다.",
                    },
                    {
                        label: "PAGINATION",
                        title: "A4 인쇄 페이지 분할",
                        meta: "non-mutating view",
                        body: "CRDT 모델을 건드리지 않고 뷰 레이어에서 A4 페이지 높이와 명시적 `page-break` 노드를 기준으로 페이지를 분할합니다.",
                    },
                ],
            },
            {
                id: "doc-export",
                heading: "DOCX · Markdown · HTML 입출력",
                code: {
                    title: "export-doc.ts",
                    lang: "typescript",
                    body: `const doc = office.doc("doc-q4-plan");

const md = doc.exportMarkdown();
const html = doc.exportHtml("Q4 제품 전략 보고서");
const docxBytes = doc.exportDocxBytes(); // Uint8Array (.docx OpenXML)`,
                },
            },
        ],
    },
    {
        slug: "editors/sheets",
        group: "에디터 가이드",
        badge: "Editor · 1,000×52 Grid & Bases",
        title: "Sheets & Bases",
        description: "뷰포트 가상 스크롤 Canvas 2D 그리드, 64개 안전 AST 수식 엔진, 그리고 동일 데이터의 그리드·칸반·간트 3중 뷰 전환.",
        editorTarget: "sheet",
        sections: [
            {
                id: "virtual-canvas",
                heading: "1,000×52 뷰포트 가상 스크롤 아키텍처",
                paragraphs: [
                    "`<canvas>` 백킹 버퍼는 전체 시트 크기(약 28,000px)가 아니라 **현재 뷰포트 크기**로만 고정 할당됩니다. `ResizeObserver`로 크기를 추적하고 가시 행·열 범위(`[visRowStart..visRowEnd]`)만 렌더링해 GPU 메모리 제한을 회피하며 60fps 스크롤을 유지합니다.",
                ],
                cards: [
                    {
                        label: "HIT TESTING",
                        title: "O(log N) 이진 탐색 좌표 매핑",
                        meta: "rowOffsets · colOffsets",
                        body: "누적 행/열 오프셋 배열에서 이진 탐색으로 클릭 좌표를 셀 인덱스로 변환합니다. 틀 고정(Row 1 / Col A)과 스티키 헤더를 우선 판별합니다.",
                    },
                    {
                        label: "FORMULA ENGINE",
                        title: "64개 안전 AST 수식",
                        meta: "no eval()",
                        body: "`XLOOKUP`, `SUMIFS`, `INDEX/MATCH`, `PMT`, `NPV`, `SPARKLINE`, 시트 간 참조(`='시트'!B2:B4`)를 순환 참조 탐지와 함께 계산합니다.",
                    },
                    {
                        label: "EXCEL PARITY",
                        title: "서식 · 필터 · 찾기/바꾸기",
                        meta: "⌘H · Context Menu",
                        body: "셀 테두리(전체/외곽/이중 밑줄), 줄바꿈(Wrap), 소수점 자릿수(`.0←`/`.00→`), 열별 체크박스 필터(`▼`), 13종 우클릭 메뉴를 제공합니다.",
                    },
                    {
                        label: "BASES VIEWS",
                        title: "그리드 ↔ 칸반 ↔ 타임라인",
                        meta: "single source of truth",
                        body: "별도 DB 마이그레이션 없이 시트 열 구조를 해석해 칸반 보드와 간트 차트로 전환하며, 우측 레코드 상세 드로어에서 즉시 수정합니다.",
                    },
                ],
            },
            {
                id: "sheet-shortcuts",
                heading: "주요 단축키",
                shortcuts: [
                    {keys: ["⌘K"], action: "명령 팔레트 — `500행 대용량 샘플 채우기`, 데이터 막대 적용", context: "전체"},
                    {keys: ["⌘F", "/", "⌘H"], action: "셀 검색 및 일괄 찾기/바꾸기", context: "그리드"},
                    {keys: ["="], action: "수식 입력 시작 — 다른 셀 클릭·드래그로 참조 자동 삽입 (6색 하이라이트)", context: "셀 편집"},
                    {keys: ["Right Click"], action: "행/열 삽입·삭제, 병합, 테두리, 메모, 열 너비 자동 맞춤 메뉴", context: "셀 / 헤더"},
                ],
            },
            {
                id: "sheet-validation-code",
                heading: "Named Ranges & 입력 검증 API",
                code: {
                    title: "sheet-validation.ts",
                    lang: "typescript",
                    body: `const sheet = office.sheet("sheet-q4-rev");

sheet.defineNamedRange("Q4_REV", "B2:B4");
sheet.range("D2:D4").setValidation({
  type: "list",
  options: ["초과 달성", "진행 중", "미달"],
});

sheet.setCell("B5", "=SUM(Q4_REV)", {
  numberFormat: "currency",
  bold: true,
});`,
                },
            },
        ],
    },
    {
        slug: "editors/slides",
        group: "에디터 가이드",
        badge: "Editor · Presentations & PPTX",
        title: "Slides",
        description: "네이티브 표·차트, 등간격 스냅 가이드, 분할 발표자 콘솔, 1클릭 테마, 그리고 OpenXML PPTX 양방향 라운드트립.",
        editorTarget: "slide",
        sections: [
            {
                id: "slide-capabilities",
                heading: "핵심 기능 규격",
                cards: [
                    {
                        label: "PRESENTER CONSOLE",
                        title: "분할 발표자 보기 ([kbd:P])",
                        meta: "Timer · Next Slide · Notes",
                        body: "발표 모드에서 현재 슬라이드와 다음 슬라이드 미리보기, 경과 타이머, 글자 크기(`A-`/`A+`) 조절이 가능한 발표자 노트를 분할 표시합니다.",
                    },
                    {
                        label: "PPTX ROUND-TRIP",
                        title: "OpenXML 양방향 가져오기·저장",
                        meta: "pptxBytesToSlideNodes()",
                        body: "배경색, 텍스트 런, 도형, 네이티브 파워포인트 표(`<a:tbl>`), 발표자 노트(`notesSlides`)까지 손실 없이 불러오고 다시 내보냅니다.",
                    },
                    {
                        label: "TABLES & CHARTS",
                        title: "편집 가능한 표 & 3종 차트",
                        meta: "bar · line · pie",
                        body: "슬라이드 내 표 셀을 더블클릭해 직접 수정하며, 막대·선·도넛 차트 수치를 인스펙터에서 즉시 갱신합니다.",
                    },
                    {
                        label: "THEMES & EXPORT",
                        title: "4종 디자인 테마 · 2× PNG · PDF",
                        meta: "applyTheme()",
                        body: "`clean-paper`, `executive-navy`, `slate-minimal`, `warm-editorial` 테마를 단일 슬라이드 또는 전체 덱에 일괄 적용합니다.",
                    },
                ],
            },
            {
                id: "doc-to-deck",
                heading: "문서 기반 덱 합성 및 PPTX 입출력",
                code: {
                    title: "slide-pipeline.ts",
                    lang: "typescript",
                    body: `// 1. Docs 목차 + 시트 바인딩 KPI를 읽어 슬라이드 덱 자동 생성
const res = office.generateDeckFromDoc({
  docUnitId: "doc-q4-plan",
  slideUnitId: "slide-exec",
  theme: "executive-navy",
});

// 2. 레이아웃 겹침 자동 보정 후 PPTX 바이트 내보내기
const slide = office.slide("slide-exec");
slide.autoFixLayout();
const pptxBytes = slide.exportPptxBytes();

// 3. 외부 .pptx 파일을 동일 워크스페이스로 다시 가져오기
await slide.importPptxBytes(pptxBytes, { replace: true });`,
                },
            },
        ],
    },
    {
        slug: "editors/boards",
        group: "에디터 가이드",
        badge: "Editor · Infinite Canvas",
        title: "Boards",
        description: "무한 줌/팬 화이트보드, 마키 다중 선택, 섹션 프레임, 자유 펜 드로잉, 그리고 충돌 회피 마인드맵 트리.",
        editorTarget: "board",
        sections: [
            {
                id: "board-tools",
                heading: "도구 모드 및 단축키",
                shortcuts: [
                    {keys: ["V"], action: "선택 도구 — 빈 캔버스 드래그로 마키 다중 선택, [kbd:Shift]+클릭 토글", context: "캔버스"},
                    {keys: ["H"], action: "화면 이동(Pan) 도구 — [kbd:Space]+드래그 또는 트랙패드 스크롤", context: "캔버스"},
                    {keys: ["P"], action: "자유 펜 드로잉 — 벡터 폴리라인 스트로크 생성", context: "캔버스"},
                    {keys: ["C"], action: "연결선 도구 — 두 카드 연결 후 선 클릭으로 라벨·곡선/직선/직각·점선 편집", context: "카드 간"},
                    {keys: ["Tab", "/", "Enter"], action: "마인드맵 하위 분기 / 형제 노드 즉시 생성 (충돌 회피 배치)", context: "노드 선택 시"},
                    {keys: ["⌘D", "/", "⌘C", "⌘V"], action: "선택 카드 복제 / 다중 복사·붙여넣기", context: "선택 상태"},
                ],
            },
            {
                id: "board-features",
                heading: "구조화 도구 & 자동 정렬",
                cards: [
                    {
                        label: "SECTION FRAMES",
                        title: "컨테이너 섹션 프레임",
                        meta: "group movement",
                        body: "프레임 내부에 포함된 카드와 스티커 메모를 자동 추적합니다. 프레임 헤더를 드래그하면 내부 개체가 함께 이동합니다.",
                    },
                    {
                        label: "AUTO LAYOUT",
                        title: "Tidy Tree 자동 정렬",
                        meta: "board.autoLayout()",
                        body: "마인드맵 계층 구조를 계산해 겹침 없이 정렬합니다. UI 버튼, `⌘K`, 그리고 MCP 도구 `board_auto_layout`에서 동일하게 호출됩니다.",
                    },
                ],
            },
        ],
    },
    {
        slug: "editors/forms",
        group: "에디터 가이드",
        badge: "Editor · Data Collection",
        title: "Forms 입력 폼",
        description: "설문·리드·요청 접수 폼을 구성하고, 제출된 응답을 연결된 SheetUnit에 실시간 적재해 Docs·Slides 수치까지 자동 갱신합니다.",
        editorTarget: "form",
        sections: [
            {
                id: "form-lifecycle",
                heading: "수집 → 시트 적재 → 보고서 연동 흐름",
                paragraphs: [
                    "`FormFacade`는 버전 관리되는 `FormSpec`을 `DocUnit`에 저장하고 대상 시트(`targetSheetId`)와 연결합니다. 응답이 제출되면 필수 입력을 검증한 뒤 시트의 다음 행에 타임스탬프와 값을 기록하고, `syncBindings()`를 자동 호출해 연결된 문서와 슬라이드 KPI를 함께 갱신합니다.",
                ],
                cards: [
                    {
                        label: "FIELD TYPES",
                        title: "7종 구조화 입력 필드",
                        meta: "text · select · rating · date",
                        body: "`text`, `textarea`, `number`, `select`, `checkbox`, `date`, `rating`(1-5) 타입과 필수 입력 검증을 지원합니다.",
                    },
                    {
                        label: "SHEET SYNC",
                        title: "시트 헤더 자동 생성 및 행 추가",
                        meta: "ensureTargetSheet()",
                        body: "대상 시트 1행에 헤더를 자동 유지하고 숫자·별점 값을 숫자 타입으로 저장해 즉시 `=AVERAGE()`·피벗 집계에 활용합니다.",
                    },
                    {
                        label: "ANALYTICS",
                        title: "실시간 응답 요약",
                        meta: "form.getSummary()",
                        body: "총 응답 수, 평균 별점·수치 합계, 선택 항목별 빈도를 시트 원본에서 직접 계산해 표시합니다.",
                    },
                    {
                        label: "AI & MCP",
                        title: "Forms 전용 MCP 도구 3종",
                        meta: "form_configure · form_submit_response",
                        body: "Claude와 Codex가 설문 폼을 생성하고 시트와 연결하거나 구조화된 응답을 직접 적재할 수 있습니다.",
                    },
                ],
            },
            {
                id: "form-sdk-code",
                heading: "SDK 폼 구성 및 응답 제출",
                code: {
                    title: "form-to-sheet.ts",
                    lang: "typescript",
                    body: `const form = office.form("form-csat");

form.setSpec({
  title: "고객 피드백 접수",
  targetSheetId: "sheet-csat",
  fields: [
    { id: "company", label: "회사명", type: "text", required: true },
    { id: "score", label: "만족도", type: "rating", required: true },
  ],
});

// sheet-csat 다음 행에 자동 기록 후 연결된 Docs/Slides 바인딩 갱신
const res = form.submitResponse({ company: "Acme Corp", score: 5 });
console.log(res.rowIndex, form.getSummary().fieldStats);`,
                },
            },
        ],
    },
    ...NON_DOC_PAGES_KO,
    {
        slug: "ai/mcp",
        group: "AI 에이전트 & MCP",
        badge: "Protocol · MCP 2025",
        title: "Claude · Codex MCP 연동",
        description: "기본 compact 모드에서는 단 5개 핵심/검색 도구만 노출해 컨텍스트 토큰을 ~88% 절감하면서, 43개 전체 기능·4종 Resources·5종 Prompts를 온디맨드 실행합니다.",
        sections: [
            {
                id: "mcp-architecture",
                heading: "클라이언트 연결 토폴로지",
                diagram: {
                    id: "mcp-topology",
                    caption: "기본 5-Tool Progressive Disclosure(--toolset compact)로 컨텍스트를 절감하면서 43+ 기능과 플러그인 도구를 온디맨드 검색·실행",
                },
                codeTabs: [
                    {
                        label: "Claude Code",
                        lang: "bash",
                        body: `# .mcp.json 작성 (기본 --toolset compact: 5개 도구만 노출, 토큰 ~88% 절감)
npx @barocss/office-sdk setup --client claude --write

# 역할별 도메인 슬라이싱 (예: 시트 + 멀티 에이전트 협업 전용 워커)
npx @barocss/office-sdk setup --client claude --toolset sheets,collab --write`,
                    },
                    {
                        label: "OpenAI Codex",
                        lang: "bash",
                        body: `# .codex/config.toml 작성 (compact 5-Tool 모드 기본 적용)
npx @barocss/office-sdk setup --client codex --write`,
                    },
                    {
                        label: "Cursor",
                        lang: "bash",
                        body: `# .cursor/mcp.json 작성
npx @barocss/office-sdk setup --client cursor --write`,
                    },
                    {
                        label: "Live HTTP Server",
                        lang: "bash",
                        body: `# 실시간 협업 서버(/api/mcp?toolset=compact)로 브라우저 탭과 즉시 동기화
PORT=5420 npm run dev:server`,
                    },
                ],
            },
            {
                id: "mcp-progressive-disclosure",
                heading: "Progressive Disclosure: 43개 → 5개 도구 축소 (--toolset)",
                paragraphs: [
                    "43개 전체 JSON Schema를 매 턴 시스템 프롬프트에 올리면 약 4,500~6,000 토큰이 상시 소모됩니다. 기본 `--toolset compact` 모드는 `tools/list`에 **5개 핵심 도구만 노출**하고, 에이전트가 `office_discover_tools`로 필요한 기능만 한/영 키워드 검색한 뒤 `office_invoke` 또는 `office_batch`로 즉시 실행합니다.",
                ],
                cards: [
                    {
                        label: "DEFAULT · 5 TOOLS",
                        title: "--toolset compact",
                        meta: "~88% context saved",
                        body: "`office_discover_tools`, `office_invoke`, `office_batch`, `workspace_list`, `office_context_pack` 5개만 노출합니다. 플러그인 도구(`office.use()`)도 자동 검색됩니다.",
                    },
                    {
                        label: "ROLE-SCOPED",
                        title: "--toolset sheets,collab",
                        meta: "multi-agent isolation",
                        body: "멀티 에이전트 워커마다 필요한 도메인만 쉼표로 지정합니다 (`docs`, `wiki`, `sheets`, `bases`, `slides`, `boards`, `forms`, `collab`, `worktree`).",
                    },
                    {
                        label: "LEGACY · ALL SCHEMAS",
                        title: "--toolset full",
                        meta: "45 schemas upfront",
                        body: "기존 자동화 스크립트나 모든 도구를 초기 목록에 바로 올려야 하는 환경에서 전체 카탈로그를 직접 노출합니다.",
                    },
                ],
            },
            {
                id: "mcp-inventory",
                heading: "전체 카탈로그: 5 Core (compact) · 43+ Capabilities · 4 Resources · 5 Prompts",
                table: {
                    headers: ["영역", "식별자", "동작 계약"],
                    rows: [
                        ["Wiki & Search", "`wiki_graph`, `wiki_create_page`, `office_list_units`, `office_search`, `office_context_pack`", "페이지 트리·백링크·깨진 링크 조회, 위키 생성, 통합 컨텍스트 팩 직렬화"],
                        ["Bases Tracker", "`bases_list_records`, `bases_update_record`", "시트 행을 스키마화된 레코드로 조회하고 상태·담당자·일정 원자적 갱신"],
                        ["Docs & Sheets", "`doc_read`, `doc_append_section`, `doc_replace_text`, `sheet_read_range`, `sheet_set_range`, `sheet_set_validation`, `office_pivot`", "문서 구조 편집, 64개 수식 계산, 데이터 유효성 검사 및 피벗 집계"],
                        ["Slides & Boards", "`slide_add_table`, `slide_add_chart`, `slide_autofix`, `board_add_sticky`, `board_add_mindmap_node`, `board_connect`, `board_auto_layout`", "슬라이드 표·차트 삽입, 겹침 자동 보정, 보드·마인드맵 트리 배치"],
                        ["Forms", "`form_get`, `form_configure`, `form_submit_response`", "입력 폼 스키마 구성, 연결된 시트 응답 행 추가 및 바인딩 자동 갱신"],
                        ["Multi-Agent Collab", "`collab_claim_lease`, `collab_release_lease`, `collab_list_leases`, `collab_add_comment`, `collab_list_comments`, `collab_resolve_comment`, `collab_audit_log`", "2D 셀·블록 영역 잠금 선점/해제, `@agent` 핸드오프 코멘트, 에이전트 감사 로그 조회"],
                        ["Safety & Visual", "`worktree_create`, `worktree_merge`, `office_sync_bindings`, `office_lint`, `office_render_preview`, `office_list_plugins`", "격리 초안 병합, 바인딩 동기화, Lint 진단, 헤드리스 SVG 스냅샷"],
                        ["MCP Resources", "`office://workspace/context`, `office://wiki/graph`, `office://bases/<id>`, `office://unit/<id>`", "클라이언트 채팅창에서 `@` 멘션으로 직접 첨부하는 읽기 전용 리소스"],
                        ["MCP Prompts", "`office-weekly-report`, `office-audit-sheet`, `office-sprint-plan`, `office-wiki-organize`, `office-mindmap-roadmap`", "클라이언트 슬래시 메뉴에서 즉시 실행하는 5종 멀티스텝 프롬프트"],
                    ],
                },
            },
        ],
    },
    {
        slug: "ai/worktree",
        group: "AI 에이전트 & MCP",
        badge: "Safety · Isolation & Lint",
        title: "AI 초안 격리 (Worktree) & Lint",
        description: "원본 워크스페이스를 직접 덮어쓰지 않고, 분기·검증·3-Way 충돌 검사 후 원자적으로 병합하는 안전 하네스.",
        sections: [
            {
                id: "worktree-flow",
                heading: "분기 → 검증 → 3-Way 병합 파이프라인",
                paragraphs: [
                    "에이전트가 시트와 보고서, 슬라이드를 연쇄 수정하다 중간 단계에서 실패하거나 잘못된 수식을 쓰면 원본이 손상됩니다. `OfficeWorktree`는 작업 시작 시점의 상태를 격리 복제하고, `lintAll()`과 헤드리스 `renderPreview()`를 통과한 변경만 원본에 병합합니다.",
                ],
                diagram: {
                    id: "sync-isolation",
                    caption: "Worktree 분기부터 Lint/SVG 게이트, 3-Way 충돌 검증 후 원자적 머지까지의 실행 흐름",
                },
                code: {
                    title: "worktree-merge.ts",
                    lang: "typescript",
                    body: `import { createOfficeWorktree } from "@barocss/office-sdk";

const wt = createOfficeWorktree(ws, {
  title: "Q4 실적 반영",
  author: "claude-agent",
});

wt.sdk.sheet("sheet-q4-rev").setCell("B2", 58_000_000);
wt.sdk.syncBindings();
wt.sdk.slide("slide-exec").autoFixLayout();

const report = wt.diff();
if (report.lint.ok) {
  // 병합 전 동일 셀에 사람의 수정이 끼어들었으면 WorktreeConflictError 발생
  wt.merge();
}`,
                },
            },
            {
                id: "headless-visual-gate",
                heading: "브라우저 없는 SVG 시각 피드백",
                paragraphs: [
                    "에이전트는 브라우저를 띄우지 않고 `office.renderPreview(unitId, { showLintOverlay: true })`로 문서·시트·슬라이드의 SVG 스냅샷을 생성합니다. 슬라이드 개체 겹침이나 캔버스 이탈 좌표는 빨간 점선 오버레이로 표시되어 에이전트가 스스로 `autoFixLayout()`을 호출할 수 있습니다.",
                ],
                callout: {
                    tone: "warning",
                    title: "충돌 발생 시 기본 정책",
                    body: "`wt.merge()`는 낙관적 3-Way 충돌 검사를 기본 수행합니다. 강제 덮어쓰기가 필요한 배치 작업에서만 명시적으로 `{ force: true }` 옵션을 전달해야 합니다.",
                },
            },
        ],
    },
    {
        slug: "ai/multi-agent",
        group: "AI 에이전트 & MCP",
        badge: "Multi-Agent · v1.3.0",
        title: "멀티 에이전트 동시 편집",
        description: "여러 AI 에이전트가 하나의 문서·시트·슬라이드를 동시에 편집할 때 영역 충돌을 차단하고, @멘션 핸드오프와 에이전트별 선택적 롤백을 보장합니다.",
        sections: [
            {
                id: "multi-agent-architecture",
                heading: "영역 잠금 · 핸드오프 · 선택적 롤백 구조",
                paragraphs: [
                    "CRDT는 바이트 수준의 병합 충돌을 막지만, 두 에이전트가 **같은 문단이나 같은 셀 범위(`B2:B5`)를 동시에 덮어쓰는 의미적 충돌**까지는 막지 못합니다. `office.collab` (`MultiAgentCoordinator`)은 TTL 기반 영역 잠금(Leases), `@agent` 핸드오프 스레드, 그리고 에이전트 단위 롤백으로 이 문제를 해결합니다.",
                ],
                diagram: {
                    id: "multi-agent-collab",
                    caption: "Finance Analyst, Writer Agent, Reviewer Agent가 office.collab을 통해 단일 워크스페이스를 충돌 없이 협업",
                },
                interactive: "multi-agent-sandbox",
                cards: [
                    {
                        label: "REGION LEASES",
                        title: "2D 범위 · 블록 겹침 차단",
                        meta: "claimLease() · scopesOverlap()",
                        body: "`range:B2:D5`와 `range:C4:E8`의 2차원 겹침, `block:1-3`과 `block:2-5`의 구간 겹침을 즉시 판별해 충돌 시 `heldBy` 정보를 반환합니다.",
                    },
                    {
                        label: "HANDOFF THREADS",
                        title: "@agent 인라인 코멘트",
                        meta: "addComment() · resolveComment()",
                        body: "`@writer-agent`, `@reviewer-agent` 멘션을 자동 추출해 다음 에이전트가 MCP `collab_list_comments`로 미해결 작업만 받아 이어갑니다.",
                    },
                    {
                        label: "SELECTIVE ROLLBACK",
                        title: "에이전트별 선택적 되돌리기",
                        meta: "runAsAgent() · rollbackEdit()",
                        body: "특정 에이전트의 수정만 마음에 들지 않을 때, 사람과 다른 에이전트의 작업은 보존한 채 해당 에이전트의 셀·블록 변경만 정밀 롤백합니다.",
                    },
                    {
                        label: "WORKTREE AUTO-MERGE",
                        title: "시트 셀 단위 3-Way 자동 병합",
                        meta: "detectConflicts()",
                        body: "서로 다른 셀(`B2` vs `D4`)을 수정한 병렬 Worktree는 거짓 충돌 없이 자동 병합하고, 정확히 같은 셀을 건드린 경우에만 충돌을 차단합니다.",
                    },
                ],
            },
            {
                id: "multi-agent-code",
                heading: "멀티 에이전트 협업 코드 예제",
                code: {
                    title: "multi-agent.ts",
                    lang: "typescript",
                    body: `const office = createOffice(ws);

// 1. Finance Agent가 B2:B5 선점 후 수정 (중복 영역 요청은 자동 차단)
const { record } = office.collab.runAsAgent(
  { unitId: "sheet-q4", actor: "finance-agent", scope: "range:B2:B5", intent: "Q4 실적 반영" },
  () => office.sheet("sheet-q4").setCell("B2", 56_000_000),
);

// 2. Writer Agent에게 @멘션 핸드오프 코멘트 남기기
const thread = office.collab.addComment({
  unitId: "doc-q4",
  target: "section:2",
  author: "finance-agent",
  body: "@writer-agent B2 확정치 반영 완료. 보고서 요약 업데이트 부탁드립니다.",
});

// 3. 필요 시 다른 에이전트 작업은 유지한 채 finance-agent 수정만 롤백
office.collab.rollbackEdit(record.id);`,
                },
                callout: {
                    tone: "tip",
                    title: "멀티 프로세스 HTTP/SSE 브로드캐스트 & 실시간 캔버스 오버레이",
                    body: "실시간 서버 모드(`apps/server`)에서는 `/api/collab/leases/claim`, `/api/collab/comments`, `/api/collab/stream`(SSE)을 통해 서로 다른 터미널의 에이전트들이 잠금을 공유하며, 브라우저 Sheets 캔버스 위에 에이전트별 점선 잠금 프레임과 배지가 실시간 표시됩니다.",
                },
            },
        ],
    },
    {
        slug: "ai/skills",
        group: "AI 에이전트 & MCP",
        badge: "CLI · Agent Skills",
        title: "Agent Skills 설치",
        description: "에이전트가 BaroCSS Office의 수식 문법, 바인딩 규칙, Worktree 병합 순서를 일관되게 따르도록 공식 SKILL.md를 배포합니다.",
        sections: [
            {
                id: "install-skill",
                heading: "클라이언트별 설치 경로",
                codeTabs: [
                    {
                        label: "Claude Code",
                        lang: "bash",
                        body: `# .claude/skills/barocss-office/SKILL.md 생성
npx @barocss/office-sdk skill install --target claude`,
                    },
                    {
                        label: "OpenAI Codex",
                        lang: "bash",
                        body: `# .codex/skills/barocss-office/SKILL.md 생성
npx @barocss/office-sdk skill install --target codex`,
                    },
                    {
                        label: "Cursor",
                        lang: "bash",
                        body: `# .cursor/skills/barocss-office/SKILL.md 생성
npx @barocss/office-sdk skill install --target cursor`,
                    },
                    {
                        label: "Antigravity",
                        lang: "bash",
                        body: `# .agents/skills/barocss-office/SKILL.md 생성
npx @barocss/office-sdk skill install --target antigravity`,
                    },
                ],
                callout: {
                    tone: "tip",
                    title: "설치 전 내용 감사",
                    body: "`npx @barocss/office-sdk skill show`를 실행하면 표준 출력으로 전체 `SKILL.md` 원문을 먼저 확인할 수 있습니다.",
                },
            },
        ],
    },
    {
        slug: "sdk/facade",
        group: "SDK & 확장",
        badge: "API Reference",
        title: "SDK API 레퍼런스",
        description: "브라우저와 Node.js에서 동일한 타입 계약으로 동작하는 `OfficeSDK` 및 도메인 Facade 메서드 명세.",
        sections: [
            {
                id: "office-sdk-api",
                heading: "OfficeSDK (진입점)",
                api: [
                    {
                        signature: "createOffice(workspace: Workspace)",
                        returns: "OfficeSDK",
                        summary: "주어진 `Workspace` 인스턴스를 감싸는 통합 Facade를 생성합니다.",
                    },
                    {
                        signature: "office.doc(id) / sheet(id) / slide(id) / board(id) / form(id)",
                        returns: "DomainFacade",
                        summary: "각 유닛 ID에 바인딩된 고수준 편집 Facade를 반환합니다.",
                    },
                    {
                        signature: "office.collab",
                        returns: "MultiAgentCoordinator",
                        summary: "멀티 에이전트 영역 잠금(`claimLease`), `@agent` 핸드오프 코멘트, `runAsAgent()` 및 선택적 롤백(`rollbackEdit`)을 제어합니다.",
                    },
                    {
                        signature: "office.syncBindings()",
                        returns: "BindingSyncReport",
                        summary: "모든 문서·슬라이드의 `{{sheet!Cell}}` 토큰을 최신 시트 수식 평가값으로 갱신합니다.",
                    },
                    {
                        signature: "office.lintAll() / office.lintUnit(unitId)",
                        returns: "WorkspaceLintReport | UnitLintReport",
                        summary: "수식 오류(`#REF!`, `#DIV/0!`), 입력 규칙 위반, 슬라이드 겹침 및 플러그인 커스텀 룰을 검사합니다.",
                    },
                    {
                        signature: "office.wikiGraph() / office.search(query, limit?)",
                        returns: "WikiGraphReport | SearchReport",
                        summary: "전체 워크스페이스의 위키 트리·백링크·깨진 링크를 계산하거나 통합 전문 검색을 수행합니다.",
                    },
                    {
                        signature: "office.use(plugin: OfficePlugin)",
                        returns: "OfficeSDK",
                        summary: "커스텀 시트 함수, Lint 룰, MCP 도구를 멱등하게 등록합니다.",
                    },
                ],
            },
            {
                id: "range-facade-api",
                heading: "SheetRangeFacade 체이닝 예제",
                code: {
                    title: "range-facade.ts",
                    lang: "typescript",
                    body: `office
  .sheet("sheet-q4-rev")
  .range("B2:B4")
  .setNumberFormat("currency")
  .setConditionalFormat("databar")
  .setStyle({ bold: true, align: "right" });`,
                },
            },
        ],
    },
    {
        slug: "sdk/plugins",
        group: "SDK & 확장",
        badge: "Extensibility · office.use()",
        title: "플러그인 API",
        description: "사내 전용 시트 수식, 정책 Lint 룰, 커스텀 AI 도구를 단일 `OfficePlugin` 객체로 패키징해 주입합니다.",
        sections: [
            {
                id: "plugin-hooks",
                heading: "확장 포인트 3종",
                cards: [
                    {
                        label: "FORMULAS",
                        title: "커스텀 시트 함수",
                        meta: "formulas: Record<string, Fn>",
                        body: "등록 즉시 AST 수식 엔진에 노출됩니다. 예: `=MARGIN(B2, C2)`.",
                    },
                    {
                        label: "LINT RULES",
                        title: "사내 컴플라이언스 검사",
                        meta: "lintRules: LintRule[]",
                        body: "Worktree 병합 게이트와 에디터 상단 Lint 배지에 자동 포함됩니다.",
                    },
                    {
                        label: "MCP TOOLS",
                        title: "도메인 전용 AI 도구",
                        meta: "tools: PluginTool[]",
                        body: "JSON Schema와 실행 핸들러를 선언하면 MCP `tools/list`에 자동 등록됩니다.",
                    },
                ],
            },
            {
                id: "plugin-example",
                heading: "구현 예제",
                code: {
                    title: "finance-plugin.ts",
                    lang: "typescript",
                    body: `import { createOffice } from "@barocss/office-sdk";
import type { OfficePlugin } from "@barocss/office-sdk";

const financePlugin: OfficePlugin = {
  name: "acme-finance",
  version: "1.1.0",
  formulas: {
    MARGIN: ([rev, cost]) => {
      const r = Number(rev ?? 0);
      const c = Number(cost ?? 0);
      return r ? Math.round(((r - c) / r) * 1000) / 10 : 0;
    },
  },
  lintRules: [
    ({ kind, unitId, office }) => {
      if (kind !== "doc") return [];
      if (!office.doc(unitId).readText().includes("SECRET-KEY")) return [];
      return [{
        unitId,
        kind: "doc",
        severity: "error",
        code: "ACME_SECRET_LEAK",
        message: "문서에 기밀 키 패턴이 포함되어 있습니다.",
        location: "document",
      }];
    },
  ],
  tools: [
    {
      name: "check_margin",
      description: "셀의 마진율이 기준치(30%) 이상인지 검증",
      inputSchema: {
        type: "object",
        properties: { sheetId: { type: "string" }, ref: { type: "string" } },
      },
      execute: (args, office) => {
        const val = Number(office.sheet(String(args.sheetId)).evaluateCell(String(args.ref)));
        return { margin: val, healthy: val >= 30 };
      },
    },
  ],
};

const office = createOffice(ws).use(financePlugin);`,
                },
            },
        ],
    },
    {
        slug: "sdk/bindings",
        group: "SDK & 확장",
        badge: "Cross-Unit Graph",
        title: "자동 수치 연동 (Live Bindings)",
        description: "시트 수식 평가 결과를 보고서(Docs)와 발표 자료(Slides)에 단방향 데이터 흐름으로 투영하는 바인딩 문법.",
        sections: [
            {
                id: "binding-diagram",
                heading: "데이터 투영 흐름",
                diagram: {
                    id: "binding-flow",
                    caption: "Sheets 원본 셀 평가 → syncBindings() → Docs 인라인 칩 및 Slides KPI 자동 갱신",
                },
                interactive: "binding-sandbox",
                code: {
                    title: "Binding Token Grammar",
                    lang: "text",
                    body: `# 원시 문법: {{<sheetUnitId>!<A1Ref>[:format]}}
{{sheet-q4-rev!B5:currency}}
{{sheet-q4-rev!C2:percent}}

# syncBindings() 실행 후 직렬화 형태 (원본 수식 추적 유지)
{{sheet-q4-rev!B5:currency => ₩145,000,000}}`,
                },
                callout: {
                    tone: "tip",
                    title: "출처 셀 추적 및 드리프트 감지",
                    body: "`office.listBindings()`는 시트 원본이 변경되어 아직 문서에 반영되지 않은 `staleCount`를 반환합니다. 에디터 상단 배지 또는 `syncBindings()` 한 번으로 전체 문서를 재동기화합니다.",
                },
            },
        ],
    },
    {
        slug: "sdk/packages",
        group: "SDK & 확장",
        badge: "npm · v2.1.0",
        title: "패키지 구성",
        description: "모노레포를 구성하는 7개 `@barocss/office-*` 패키지의 계층형 의존 구조와 개별 설치 기준.",
        sections: [
            {
                id: "package-layers",
                heading: "의존 계층 아키텍처",
                diagram: {
                    id: "package-graph",
                    caption: "하위 스키마·코어 계층에서 도메인 엔진, 최상위 통합 SDK로의 단방향 의존 그래프",
                },
            },
            {
                id: "package-matrix",
                heading: "배포 패키지 목록 (v2.1.0)",
                table: {
                    headers: ["패키지", "버전", "책임 범위"],
                    rows: [
                        ["`@barocss/office-sdk`", "2.1.0", "통합 Facade(**8개 앱**: Docs·Sheets·Slides·Boards·Forms·Database·Notebook·**Spec Studio Pro**), 모호성 큐·`Flow→Board`·SDD 번들, `office.automations`, Multi-Agent Collab, 66+도구 5-Tool Compact MCP CLI"],
                        ["`@barocss/office-core`", "2.1.0", "`Workspace`, `DocUnit`, `SheetUnit`, CRDT `ProjectRecord`(Constitution·Non-Goals), 8유닛 Local/HTTP/SSE 동기화 어댑터"],
                        ["`@barocss/office-schemas`", "2.1.0", "Docs·Sheets·Slides·Boards + 네이티브 `OFFICE_FORM_SCHEMA`, `OFFICE_DATABASE_SCHEMA`, `OFFICE_NOTEBOOK_SCHEMA`, `OFFICE_SPEC_SCHEMA`(`ux_spec` 포함)"],
                        ["`@barocss/office-doc`", "2.1.0", "문서 연산, 블록 드래그·집중 모드·`{{` 바인딩·2단 컬럼·A4 머리글/바닥글·이미지 붙여넣기·DOCX I/O"],
                        ["`@barocss/office-sheet`", "2.1.0", "68개 AST 수식 엔진·자동완성·서식 복사·틀 고정·조건부 서식·멀티 시트 탭·피벗·XLSX I/O"],
                        ["`@barocss/office-slide`", "2.1.0", "슬라이드(썸네일 DnD·레이어·바닥글)·보드(타이머·투표·클러스터·Mermaid·Flow→Board)·PPTX 양방향 I/O"],
                        ["`@barocss/office-ai-harness`", "2.1.0", "AI 수정 제안 미리보기, Worktree PR 리뷰 인박스, LLM Tool Loop 실행기"],
                    ],
                },
            },
        ],
    },
];

export function getDocGroups(locale: AppLocale = "ko"): readonly string[] {
    return locale === "en" ? DOC_GROUPS_EN : DOC_GROUPS;
}

export function getDocPages(locale: AppLocale = "ko"): DocPage[] {
    return locale === "en" ? DOC_PAGES_EN : DOC_PAGES;
}

export function findDocPage(slug: string, locale: AppLocale = "ko"): DocPage {
    const clean = slug.replace(/^\/+|\/+$/g, "");
    const list = getDocPages(locale);
    return list.find(p => p.slug === clean) ?? list[0];
}
