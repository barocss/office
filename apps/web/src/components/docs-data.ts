export type DocEditorTarget = "doc" | "sheet" | "slide" | "board";

export interface DocSectionBlock {
    id: string;
    heading: string;
    paragraphs?: string[];
    bullets?: string[];
    code?: {
        title?: string;
        lang: string;
        body: string;
    };
    table?: {
        headers: string[];
        rows: string[][];
    };
    callout?: {
        title: string;
        body: string;
    };
}

export interface DocPage {
    slug: string;
    group: string;
    title: string;
    description: string;
    editorTarget?: DocEditorTarget;
    sections: DocSectionBlock[];
}

export const DOC_GROUPS = [
    "시작하기",
    "에디터 가이드",
    "AI 에이전트 & MCP",
    "SDK & 확장",
] as const;

export const DOC_PAGES: DocPage[] = [
    {
        slug: "getting-started",
        group: "시작하기",
        title: "빠른 시작",
        description: "5분 안에 BaroCSS Office SDK를 설치하고 문서·시트·슬라이드를 코드나 AI 에이전트로 편집해 보세요.",
        editorTarget: "doc",
        sections: [
            {
                id: "install",
                heading: "설치",
                paragraphs: [
                    "브라우저 체험은 별도 설치 없이 상단 '바로 시작하기' 버튼으로 바로 열 수 있습니다. Node.js 앱이나 AI 에이전트에서 사용하려면 아래 두 패키지를 설치합니다.",
                ],
                code: {
                    title: "Terminal",
                    lang: "bash",
                    body: `npm install @barocss/office-core @barocss/office-sdk`,
                },
            },
            {
                id: "first-workspace",
                heading: "첫 워크스페이스 만들기",
                paragraphs: [
                    "Workspace 하나에 문서(doc), 시트(sheet), 슬라이드(slide)를 함께 담을 수 있으며, 모든 파일은 같은 API로 읽고 수정할 수 있습니다.",
                ],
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
  body: "이번 분기 총 매출은 {{sheet-q4!B4:currency}}입니다.",
});

office.syncBindings();
console.log(office.doc("doc-q4").readText());`,
                },
            },
            {
                id: "cli-mcp",
                heading: "AI 에이전트와 바로 연결하기",
                paragraphs: [
                    "코드를 작성하지 않고도 CLI 명령 한 줄로 Claude Code, Codex, Cursor에서 오피스 파일을 직접 읽고 편집할 수 있습니다.",
                ],
                code: {
                    title: "Terminal",
                    lang: "bash",
                    body: `# Stdio MCP 서버 실행 (로컬 JSON 파일 자동 저장)
npx @barocss/office-sdk mcp --file ./workspace.json

# 에이전트 전용 SKILL.md 설치
npx @barocss/office-sdk skill install --target claude`,
                },
            },
        ],
    },
    {
        slug: "concepts",
        group: "시작하기",
        title: "핵심 개념",
        description: "Workspace, Unit, 실시간 공동 편집, 그리고 기존 오피스 파일(DOCX·XLSX·PPTX)과의 호환 구조를 이해합니다.",
        sections: [
            {
                id: "workspace-and-units",
                heading: "Workspace와 Unit",
                paragraphs: [
                    "BaroCSS Office에서 하나의 프로젝트 공간이 Workspace이고, 그 안의 개별 파일이 Unit입니다. 문서(doc), 시트(sheet), 슬라이드(slide), 보드(board)가 모두 하나의 워크스페이스 안에서 서로를 참조할 수 있습니다.",
                ],
                table: {
                    headers: ["종류", "용도", "주요 입출력 포맷"],
                    rows: [
                        ["Docs", "보고서, 기획서, 회의록 작성 및 변경 추적", "DOCX, Markdown, HTML, 인쇄(A4)"],
                        ["Sheets & Bases", "수식 계산, 데이터 검증, 피벗, 칸반 보드 뷰", "XLSX, CSV, JSON"],
                        ["Slides", "발표 자료, 표, 실시간 차트, 발표자 모드", "PPTX, SVG 스냅샷"],
                        ["Boards", "무한 화이트보드, 스티커 메모, 마인드맵", "JSON, SVG 스냅샷"],
                    ],
                },
            },
            {
                id: "sync-modes",
                heading: "로컬 단독 실행과 실시간 서버 동기화",
                bullets: [
                    "단독 실행 모드: 서버 없이 브라우저(LocalStorage)나 로컬 JSON 파일만으로 바로 작업하고 저장합니다.",
                    "실시간 서버 모드: HTTP/SSE 동기화 서버에 연결하면 여러 사람과 AI 에이전트가 같은 문서를 동시에 편집해도 충돌 없이 자동 병합됩니다.",
                    "실행 취소(⌘Z) 격리: 다른 사람이나 AI가 문서를 수정해도 내가 누르는 ⌘Z는 내 편집 내역만 정확히 되돌립니다.",
                ],
            },
        ],
    },
    {
        slug: "editors/docs",
        group: "에디터 가이드",
        title: "Docs 문서 작성",
        description: "블록 단위 편집, 표 작업, 변경 추적(Track Changes), 그리고 DOCX·Markdown 내보내기 방법을 안내합니다.",
        editorTarget: "doc",
        sections: [
            {
                id: "block-editing",
                heading: "블록 편집 및 재정렬",
                bullets: [
                    "문단 왼쪽의 + 버튼으로 제목, 목록, 체크리스트, 콜아웃, 코드 블록, 표, 수식, 페이지 나누기를 바로 추가할 수 있습니다.",
                    "⋮⋮ 핸들을 드래그해 문단과 표의 순서를 자유롭게 바꾸거나 복제·삭제할 수 있습니다.",
                    "텍스트를 드래그하면 선택 영역 위에 서식 미니 툴바(굵게, 기울임, 링크, 형광펜, 색상)가 바로 열립니다.",
                ],
            },
            {
                id: "track-changes",
                heading: "변경 추적 (Track Changes) & 링크",
                paragraphs: [
                    "검토 모드에서 수정된 텍스트는 삽입/삭제 표시로 구분되며, 제안된 각 항목을 클릭해 건별로 수락하거나 거절할 수 있습니다. 링크를 클릭하면 이동·URL 수정·제거 팝오버가 열립니다.",
                ],
            },
            {
                id: "office-wiki",
                heading: "팀 위키 (Wiki), [[ 실시간 자동완성 · 마크다운 즉시 변환",
                paragraphs: [
                    "본문에서 [[를 입력하면 위키 페이지 검색 팝업이 즉시 열려 엔터 한 번으로 연결하거나 새 페이지를 바로 생성할 수 있습니다. 삽입된 [[페이지 제목]]은 클릭 가능한 인라인 위키 칩으로 렌더링되며, 줄 맨 앞에서 # , ## , - , 1. , [] , > , ``` , --- 입력 후 스페이스바를 누르면 마크다운 블록으로 자동 변환됩니다.",
                ],
            },
            {
                id: "doc-export",
                heading: "DOCX · Markdown · HTML 내보내기",
                code: {
                    title: "export-doc.ts",
                    lang: "typescript",
                    body: `const doc = office.doc("doc-q4-plan");

const markdown = doc.exportMarkdown();
const html = doc.exportHtml("Q4 제품 전략 보고서");
const docxBytes = doc.exportDocxBytes(); // Uint8Array (.docx)`,
                },
            },
        ],
    },
    {
        slug: "editors/sheets",
        group: "에디터 가이드",
        title: "Sheets & Bases",
        description: "수식 빌더, 범위 이름(Named Ranges), 데이터 유효성 검사, 그리고 그리드↔칸반 뷰 전환 기능을 설명합니다.",
        editorTarget: "sheet",
        sections: [
            {
                id: "formulas",
                heading: "수식 입력과 시트 간 참조",
                paragraphs: [
                    "셀에 =을 입력한 뒤 다른 셀이나 범위를 클릭·드래그하면 수식에 참조가 자동으로 삽입되고, 최대 6가지 색상의 점선 박스로 참조 범위가 표시됩니다.",
                ],
                bullets: [
                    "기본 집계 및 조건 함수: SUM, AVERAGE, MIN, MAX, COUNT, IF, SUMIFS, COUNTIF, VLOOKUP, INDEX/MATCH",
                    "재무 및 시각화 함수: PMT, NPV, SPARKLINE(B2:B5, \"bar\")",
                    "시트 간 참조: ='Q4 매출 지표'!B2:B4 형태로 다른 시트 값을 직접 참조",
                ],
            },
            {
                id: "excel-formatting-and-filter",
                heading: "1,000×52 가상 스크롤 캔버스, 엑셀급 서식 & 열별 체크박스 필터",
                bullets: [
                    "1,000행 × 52열(A..AZ) 뷰포트 가상 스크롤 Canvas 2D 엔진으로 대용량 시트를 60fps로 스크롤하며, 열/행 헤더와 틀 고정(Row 1 / Col A)이 항상 상단·좌측에 유지됩니다.",
                    "셀 테두리(전체/외곽/하단 굵은선/이중 밑줄), 텍스트 줄바꿈(Wrap Text), 소수점 자릿수 조절(.0← / .00→)을 모든 숫자·통화·퍼센트 서식에 즉시 적용할 수 있습니다.",
                    "셀·행·열 헤더에서 우클릭하면 잘라내기·복사·붙여넣기·행/열 삽입·삭제·병합·테두리·메모·열 너비 자동 맞춤 컨텍스트 메뉴가 열립니다.",
                    "상단 '필터'를 켜면 각 열 헤더에 ▼ 배지가 표시되어 고유값 체크박스 필터링과 정렬을 바로 수행할 수 있으며, ⌘H로 찾기 및 일괄 바꾸기를 실행합니다.",
                ],
            },
            {
                id: "validation-and-bases",
                heading: "Bases 3종 뷰 (그리드 · 칸반 · 타임라인 간트) & 레코드 상세 드로어",
                paragraphs: [
                    "셀에 드롭다운 목록(list), 체크박스(checkbox), 숫자 범위(number) 규칙을 지정할 수 있습니다. 하나의 시트를 상단 '그리드 | 칸반 | 타임라인' 스위치로 즉시 전환할 수 있으며, 타임라인(간트) 뷰에서 ‹/› 버튼으로 일정을 ±1일 이동하거나 칸반 카드·간트 바를 클릭해 우측 레코드 상세 드로어에서 상태·담당자·시작일·마감일·메모를 실시간 편집할 수 있습니다.",
                ],
                code: {
                    title: "sheet-validation.ts",
                    lang: "typescript",
                    body: `const sheet = office.sheet("sheet-q4-rev");

sheet.defineNamedRange("Q4_REV", "B2:B4");
sheet.range("D2:D4").setValidation({
  type: "list",
  options: ["초과 달성", "진행 중", "미달"],
});

sheet.setCell("B5", "=SUM(Q4_REV)", { numberFormat: "currency", bold: true });`,
                },
            },
        ],
    },
    {
        slug: "editors/slides",
        group: "에디터 가이드",
        title: "Slides 프레젠테이션",
        description: "표·차트 삽입, 정렬 가이드, 발표자 모드, 문서 기반 슬라이드 자동 생성, PPTX 저장을 다룹니다.",
        editorTarget: "slide",
        sections: [
            {
                id: "tables-charts",
                heading: "표, 실시간 차트 및 정렬 가이드",
                bullets: [
                    "슬라이드 안에 표를 넣고 셀을 더블클릭해 직접 수정할 수 있으며, PPTX 내보내기 시 네이티브 파워포인트 표로 저장됩니다.",
                    "막대(bar), 선(line), 도넛(pie) 차트를 슬라이드에 배치하고 항목/수치를 인스펙터에서 즉시 편집할 수 있습니다.",
                    "개체를 드래그하면 중앙 정렬선과 등간격 거리(px) 가이드가 자동으로 나타나 깔끔하게 배치됩니다.",
                ],
            },
            {
                id: "presenter-and-themes",
                heading: "발표자 콘솔 (Presenter View), 4종 테마 & 2× PNG / PDF 내보내기",
                bullets: [
                    "발표 모드에서 '발표자 보기(P)'를 켜면 왼쪽에 현재 슬라이드, 오른쪽에 다음 슬라이드 실시간 미리보기·경과 타이머·현재 시각·글자 크기(A-/A+) 조절 가능한 발표자 노트가 분할 표시됩니다.",
                    "AI Space 독과 Classic 리본 모두에서 4종 디자인 테마를 1클릭으로 현재 슬라이드 또는 전체 덱에 적용할 수 있으며, PPTX 가져오기/내보내기 양방향 라운드트립과 2× PNG·PDF 인쇄를 지원합니다.",
                ],
            },
            {
                id: "doc-to-deck",
                heading: "문서에서 슬라이드 자동 생성 (Docs → Deck)",
                paragraphs: [
                    "작성해 둔 보고서(Docs)의 제목 구조와 시트 KPI를 읽어 발표용 슬라이드 덱을 한 번에 생성할 수 있습니다.",
                ],
                code: {
                    title: "generate-deck.ts",
                    lang: "typescript",
                    body: `const result = office.generateDeckFromDoc({
  docUnitId: "doc-q4-plan",
  slideUnitId: "slide-exec",
  theme: "clean-paper",
});

// 자동 레이아웃 겹침 보정 후 PPTX 바이트 생성
const pptxBytes = office.slide("slide-exec").exportPptxBytes();`,
                },
            },
        ],
    },
    {
        slug: "editors/boards",
        group: "에디터 가이드",
        title: "Boards 화이트보드 & 마인드맵",
        description: "무한 캔버스에서 스티커 메모를 붙이고 마인드맵 하위 가지를 분기하는 방법을 안내합니다.",
        editorTarget: "board",
        sections: [
            {
                id: "board-controls",
                heading: "Boards Pro 조작 (다중 선택 · 프레임 · 자유 펜 · 연결선 라벨)",
                bullets: [
                    "선택 모드(V)에서 빈 공간을 드래그하면 마키 다중 선택이 가능하며, Shift+클릭·일괄 정렬·복사/붙여넣기(⌘C/⌘V)·우클릭 컨텍스트 메뉴를 지원합니다.",
                    "섹션 프레임(F)을 만들어 카드를 묶으면 프레임을 드래그할 때 내부 카드가 함께 이동하며, 펜(P)으로 캔버스 위에 자유롭게 스케치할 수 있습니다.",
                    "연결선을 클릭하면 중앙에 라벨을 붙이거나 곡선/직선/직각·점선 스타일을 바꿀 수 있고, 완성된 보드는 SVG 또는 2x PNG 이미지로 저장합니다.",
                ],
            },
            {
                id: "mindmap-branching",
                heading: "충돌 회피 하위 분기 & 자석 연결선",
                paragraphs: [
                    "마인드맵 노드를 선택하고 '하위 분기'를 누르면 기존 카드와 겹치지 않는 빈 위치에 하위 노드가 자동 생성되고 부드러운 곡선 화살표로 연결됩니다. 카드를 드래그하면 연결된 모든 선이 실시간으로 따라옵니다.",
                ],
            },
        ],
    },
    {
        slug: "ai/mcp",
        group: "AI 에이전트 & MCP",
        title: "Claude · Codex MCP 연동 (33 Tools)",
        description: "Claude Code, Claude Desktop, OpenAI Codex, Cursor에서 33개 도구·Resources·Prompts를 1줄로 연결하는 전체 가이드입니다.",
        sections: [
            {
                id: "mcp-setup",
                heading: "1줄 클라이언트 자동 설정 (Claude · Codex · Cursor)",
                paragraphs: [
                    "setup 명령으로 클라이언트별 공식 설정(.mcp.json 또는 .codex/config.toml)을 바로 생성하거나 출력할 수 있습니다. MCP Resources(office://unit/..., office://wiki/graph, office://bases/...)와 5종 내장 Prompts가 함께 활성화됩니다.",
                ],
                code: {
                    title: "Terminal",
                    lang: "bash",
                    body: `# Claude Code (.mcp.json 생성)
npx @barocss/office-sdk setup --client claude --write

# OpenAI Codex CLI (.codex/config.toml 생성)
npx @barocss/office-sdk setup --client codex --write

# Cursor (.cursor/mcp.json 생성)
npx @barocss/office-sdk setup --client cursor --write`,
                },
            },
            {
                id: "mcp-tools",
                heading: "제공되는 33개 MCP 도구 · Resources · Prompts",
                table: {
                    headers: ["카테고리", "도구 / 리소스", "설명"],
                    rows: [
                        ["Wiki & 탐색", "wiki_graph, wiki_create_page, office_list_units, office_search, office_context_pack", "페이지 트리·백링크·깨진 [[링크]] 조회, 새 위키 페이지 생성, 통합 검색"],
                        ["Bases 트래커", "bases_list_records, bases_update_record", "시트를 칸반/타임라인(간트) 레코드로 조회하고 상태·담당자·일정 직접 수정"],
                        ["Docs & Sheets", "doc_read, doc_append_section, doc_replace_text, sheet_read_range, sheet_set_range, sheet_set_validation, office_pivot", "문서 편집, 64개 시트 수식, 데이터 유효성 검사, 피벗 집계"],
                        ["Slides & Boards", "slide_add_table, slide_add_chart, slide_autofix, board_add_sticky, board_add_mindmap_node, board_connect, board_auto_layout", "슬라이드 표·차트, 무한 화이트보드 스티커·마인드맵 자동 정렬"],
                        ["Worktree & 검증", "worktree_create, worktree_merge, office_sync_bindings, office_lint, office_render_preview, office_list_plugins", "초안 격리 병합, 수치 바인딩 동기화, Lint, SVG 시각 프리뷰"],
                        ["MCP Resources", "office://workspace/context, office://wiki/graph, office://bases/<id>, office://unit/<id>", "Claude/Cursor 채팅에서 @멘션으로 바로 첨부 가능한 실시간 리소스"],
                        ["MCP Prompts", "office-weekly-report, office-audit-sheet, office-sprint-plan, office-wiki-organize, office-mindmap-roadmap", "클라이언트 슬래시 메뉴에서 바로 실행하는 5종 정형 워크플로"],
                    ],
                },
            },
        ],
    },
    {
        slug: "ai/worktree",
        group: "AI 에이전트 & MCP",
        title: "AI 초안 격리 (Worktree) & Lint",
        description: "원본을 망가뜨리지 않고 AI가 별도 초안에서 편집·검사·시각 확인 후 안전하게 병합하는 흐름입니다.",
        sections: [
            {
                id: "worktree-flow",
                heading: "왜 Worktree 격리가 필요한가",
                paragraphs: [
                    "AI 에이전트가 여러 문서를 한꺼번에 고치다 중간에 실패하면 원본이 반쯤 망가질 수 있습니다. OfficeWorktree는 Git 브랜치처럼 전체 워크스페이스를 격리 복제한 뒤, Lint와 Diff 검토를 통과했을 때만 원본에 반영합니다.",
                ],
                code: {
                    title: "worktree-pr.ts",
                    lang: "typescript",
                    body: `import { createOfficeWorktree } from "@barocss/office-sdk";

const wt = createOfficeWorktree(ws, { title: "Q4 실적 업데이트", author: "claude" });

wt.sdk.sheet("sheet-q4-rev").setCell("B2", 58_000_000);
wt.sdk.syncBindings();
wt.sdk.slide("slide-exec").autoFixLayout();

const report = wt.diff();
if (report.lint.ok) {
  wt.merge(); // 그사이 사람이 같은 셀을 수정했다면 WorktreeConflictError로 안전 차단
}`,
                },
            },
            {
                id: "visual-feedback",
                heading: "브라우저 없는 SVG 시각 피드백",
                paragraphs: [
                    "AI 에이전트는 브라우저를 띄우지 않고도 office.renderPreview(unitId, { showLintOverlay: true })로 문서·시트·슬라이드의 SVG 스냅샷을 받아 개체 겹침이나 잘림을 직접 확인할 수 있습니다.",
                ],
            },
        ],
    },
    {
        slug: "ai/skills",
        group: "AI 에이전트 & MCP",
        title: "Agent Skills 설치",
        description: "Claude Code, Codex, Cursor, Antigravity에 BaroCSS Office 전용 SKILL.md를 한 줄로 설치합니다.",
        sections: [
            {
                id: "install-skill",
                heading: "1줄 설치 명령",
                paragraphs: [
                    "에이전트가 BaroCSS Office의 수식 규칙, 바인딩 문법, Worktree 병합 순서를 실수 없이 따르도록 공식 SKILL.md를 바로 설치할 수 있습니다.",
                ],
                code: {
                    title: "Terminal",
                    lang: "bash",
                    body: `# Claude Code (.claude/skills/barocss-office/SKILL.md)
npx @barocss/office-sdk skill install --target claude

# Codex / Cursor / Antigravity
npx @barocss/office-sdk skill install --target codex
npx @barocss/office-sdk skill install --target cursor
npx @barocss/office-sdk skill install --target antigravity

# 설치 전 내용 미리보기
npx @barocss/office-sdk skill show`,
                },
            },
        ],
    },
    {
        slug: "sdk/facade",
        group: "SDK & 확장",
        title: "SDK API 레퍼런스",
        description: "브라우저와 Node.js에서 동일하게 동작하는 OfficeSDK 주요 메서드를 정리했습니다.",
        sections: [
            {
                id: "facade-overview",
                heading: "핵심 Facade API",
                table: {
                    headers: ["객체", "주요 메서드", "역할"],
                    rows: [
                        ["OfficeSDK", "doc(), sheet(), slide(), search(), lintAll(), syncBindings(), use()", "워크스페이스 진입점 및 통합 작업"],
                        ["DocFacade", "readText(), readOutline(), appendSection(), insertTableFromData(), replaceText()", "문서 읽기/쓰기 및 내보내기"],
                        ["SheetFacade", "setCell(), setTable(), range(), defineNamedRange(), evaluateCell(), pivot()", "시트 편집, 수식 계산, 범위 제어"],
                        ["SheetRangeFacade", "setValues(), setStyle(), setNumberFormat(), setValidation(), clear()", "체이닝 방식의 범위 일괄 조작"],
                        ["SlideFacade", "listSlides(), appendSlide(), addTable(), addChart(), autoFixLayout()", "슬라이드 편집 및 레이아웃 보정"],
                    ],
                },
            },
            {
                id: "range-example",
                heading: "Fluent RangeFacade 예제",
                code: {
                    title: "range-facade.ts",
                    lang: "typescript",
                    body: `office
  .sheet("sheet-q4-rev")
  .range("B2:B4")
  .setNumberFormat("currency")
  .setConditionalFormat("databar");`,
                },
            },
        ],
    },
    {
        slug: "sdk/plugins",
        group: "SDK & 확장",
        title: "플러그인 API (office.use)",
        description: "사내 전용 스프레드시트 수식, 커스텀 Lint 검사 규칙, 커스텀 AI 도구를 플러그인으로 등록합니다.",
        sections: [
            {
                id: "plugin-guide",
                heading: "플러그인 등록하기",
                paragraphs: [
                    "office.use(plugin)으로 커스텀 함수를 등록하면 시트 수식과 Lint 검사에 즉시 반영됩니다. 같은 이름의 플러그인을 중복 등록해도 안전하게 무시됩니다.",
                ],
                code: {
                    title: "finance-plugin.ts",
                    lang: "typescript",
                    body: `import { createOffice } from "@barocss/office-sdk";
import type { OfficePlugin } from "@barocss/office-sdk";

const financePlugin: OfficePlugin = {
  name: "acme-finance",
  version: "1.0.0",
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
      if (!office.doc(unitId).readText().includes("CONFIDENTIAL-KEY")) return [];
      return [{
        unitId,
        kind: "doc",
        severity: "error",
        code: "ACME_SECRET_LEAK",
        message: "문서에 기밀 키가 포함되어 있습니다.",
        location: "document",
      }];
    },
  ],
  tools: [
    {
      name: "check_margin",
      description: "특정 셀의 마진율이 30% 이상인지 확인",
      inputSchema: { type: "object", properties: { sheetId: { type: "string" }, ref: { type: "string" } } },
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
        title: "자동 수치 연동 (Live Bindings)",
        description: "시트 셀 값을 보고서(Docs)와 발표 자료(Slides)에 실시간으로 연결해 수동 복사를 없앱니다.",
        sections: [
            {
                id: "binding-syntax",
                heading: "토큰 문법",
                paragraphs: [
                    "문서나 슬라이드 텍스트에 아래 형식의 바인딩 토큰을 넣으면, 시트 계산 결과가 자동으로 채워지고 UI에서는 클릭 가능한 수치 칩으로 표시됩니다.",
                ],
                code: {
                    title: "Binding Syntax",
                    lang: "text",
                    body: `# 통화 서식 연동
{{sheet-q4-rev!B5:currency}}

# 퍼센트 서식 연동
{{sheet-q4-rev!C2:percent}}

# 동기화 실행 후 결과 저장 형태
{{sheet-q4-rev!B5:currency => ₩145,000,000}}`,
                },
                callout: {
                    title: "클릭 한 번으로 출처 셀 확인",
                    body: "Docs 에디터에서 바인딩 칩을 클릭하면 연결된 시트 ID, 원본 수식, 최신 계산값을 바로 확인하고 해당 시트로 이동할 수 있습니다.",
                },
            },
        ],
    },
    {
        slug: "sdk/packages",
        group: "SDK & 확장",
        title: "패키지 구성 (v1.1.0)",
        description: "npm에 배포된 7개 @barocss/office-* 1.1.0 패키지의 역할과 의존 관계를 정리했습니다.",
        sections: [
            {
                id: "package-matrix",
                heading: "전체 패키지 목록",
                table: {
                    headers: ["패키지", "버전", "역할"],
                    rows: [
                        ["@barocss/office-sdk", "1.1.0", "통합 SDK, Wiki Graph, Bases, Boards Pro, SlideFacade(테마/PPTX 가져오기), Worktree, Plugin API, 33-Tool MCP & setup CLI"],
                        ["@barocss/office-core", "1.1.0", "Workspace, DocUnit, SheetUnit, HTTP/Local 저장소 실시간 동기화"],
                        ["@barocss/office-schemas", "1.1.0", "Docs, Sheets(border/wrapText), Slides/Boards(frame/freehand/connector) 스키마"],
                        ["@barocss/office-doc", "1.1.0", "문서 편집 엔진, 마크다운 즉시 입력 규칙, [[ 위키링크 자동완성, A4 페이지네이션, 변경 추적, DOCX 양방향 입출력"],
                        ["@barocss/office-sheet", "1.1.0", "수식 엔진(64개 함수), 1,000×52 가상 스크롤 시트, 소수점·테두리·줄바꿈, Bases 3종 뷰, 피벗, XLSX 양방향 입출력"],
                        ["@barocss/office-slide", "1.1.0", "슬라이드/보드 모델(프레임·자유 드로잉·연결선), 표/차트, PPTX 양방향 입출력"],
                        ["@barocss/office-ai-harness", "1.1.0", "AI 수정 제안 미리보기, 승인 워크플로, LLM Tool Loop"],
                    ],
                },
            },
        ],
    },
];

export function findDocPage(slug: string): DocPage {
    const clean = slug.replace(/^\/+|\/+$/g, "");
    return DOC_PAGES.find(p => p.slug === clean) ?? DOC_PAGES[0];
}
