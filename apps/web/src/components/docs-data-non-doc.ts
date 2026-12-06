import type {DocPage} from "./docs-data.ts";

export const NON_DOC_GROUP_KO = "협업 도메인 (v2.2)" as const;
export const NON_DOC_GROUP_EN = "Collaborative Domains (v2.2)" as const;

export const NON_DOC_PAGES_KO: DocPage[] = [
    {
        slug: "domains/workflow",
        group: NON_DOC_GROUP_KO,
        badge: "Domain · DAG Automation",
        title: "Workflow 자동화 파이프라인",
        description: "CI/CD 배포·승인·Webhook 자동화 흐름을 CRDT 기반 DAG로 공동 설계하고, 순환 참조 검사(lint)와 Pipeline YAML 내보내기, Headless SVG 프리뷰까지 지원합니다.",
        editorTarget: "workflow",
        sections: [
            {
                id: "workflow-overview",
                heading: "핵심 기능 및 협업 모델",
                paragraphs: [
                    "`WorkflowFacade`는 노드(`trigger`, `action`, `condition`, `approval`, `parallel`)와 조건부 엣지를 CRDT 그래프에 저장합니다. 사람과 AI 에이전트가 동시에 단계를 추가해도 충돌 없이 병합되며, 위상 정렬(`topologicalOrder()`)과 린터(`lint()`)로 실행 가능성을 즉시 검증합니다.",
                ],
                cards: [
                    {
                        label: "DAG LINT",
                        title: "순환 참조·고립 노드 자동 탐지",
                        meta: "workflow.lint()",
                        body: "사이클, 트리거 누락, 연결되지 않은 고립 노드를 실시간으로 진단해 배포 전 파이프라인 오류를 차단합니다.",
                    },
                    {
                        label: "YAML EXPORT",
                        title: "Pipeline YAML 내보내기",
                        meta: "workflow.exportPipelineYaml()",
                        body: "설계한 DAG를 GitHub Actions·CI 파이프라인에서 바로 활용할 수 있는 표준 YAML 문자열로 변환합니다.",
                    },
                    {
                        label: "HEADLESS SVG",
                        title: "시각적 프리뷰 렌더링",
                        meta: "office.renderPreview(id)",
                        body: "브라우저 없이 Node.js에서도 노드·엣지 레이아웃을 SVG로 렌더링해 PR 리뷰나 슬랙 알림에 첨부할 수 있습니다.",
                    },
                    {
                        label: "AI & MCP",
                        title: "Workflow 전용 MCP 도구 3종",
                        meta: "workflow_get · workflow_add_node · workflow_connect",
                        body: "AI 에이전트가 파이프라인 상태를 읽고 새 배포·테스트 노드를 추가한 뒤 엣지로 연결할 수 있습니다.",
                    },
                ],
            },
            {
                id: "workflow-sdk",
                heading: "SDK 파이프라인 구성 및 YAML 내보내기",
                code: {
                    title: "workflow-pipeline.ts",
                    lang: "typescript",
                    body: `const wf = office.workflow("wf-ci-pipeline");
wf.setHeader({ title: "Production Canary Deploy", version: "1.0.0" });

const trigger = wf.addNode({ id: "n-push", kind: "trigger", label: "Git Push (main)" });
const test = wf.addNode({ id: "n-test", kind: "action", label: "Run Vitest & E2E" });
const deploy = wf.addNode({ id: "n-deploy", kind: "action", label: "Canary 10% Rollout" });

wf.connect(trigger.id, test.id);
wf.connect(test.id, deploy.id, { label: "on pass" });

console.log(wf.topologicalOrder());
console.log(wf.lint());
const yaml = wf.exportPipelineYaml();`,
                },
            },
        ],
    },
    {
        slug: "domains/flags",
        group: NON_DOC_GROUP_KO,
        badge: "Domain · Progressive Delivery",
        title: "Feature Flags 기능 플래그",
        description: "환경별(dev/staging/prod) 롤아웃 비율과 타겟팅 규칙을 CRDT로 공동 관리하고, 결정적 평가 엔진(`evaluate()`)으로 런타임 분기를 검증합니다.",
        editorTarget: "flags",
        sections: [
            {
                id: "flags-overview",
                heading: "점진적 롤아웃과 결정적 평가",
                paragraphs: [
                    "`FlagsFacade`는 boolean·string·number·json 플래그와 환경별 롤아웃 비율(0–100%), 사용자 속성 타겟팅 규칙을 단일 CRDT 문서에 보관합니다. `evaluate(key, context)`는 동일한 `userId`에 대해 항상 일관된 버킷 결과를 반환합니다.",
                ],
                cards: [
                    {
                        label: "EVALUATOR",
                        title: "결정적 버킷 평가 엔진",
                        meta: "flags.evaluate(key, ctx)",
                        body: "환경(`env`), 사용자 ID, 커스텀 속성을 기준으로 킬 스위치·타겟팅·퍼센트 롤아웃을 즉시 평가합니다.",
                    },
                    {
                        label: "LINT",
                        title: "중복·충돌 규칙 검사",
                        meta: "flags.lint()",
                        body: "유효하지 않은 롤아웃 범위, 비활성 플래그의 모순된 규칙, 설명 누락을 자동으로 점검합니다.",
                    },
                    {
                        label: "HEADLESS SVG",
                        title: "플래그 매트릭스 프리뷰",
                        meta: "office.renderPreview(id)",
                        body: "전체 플래그의 환경별 ON/OFF 상태와 롤아웃 게이지를 한눈에 보는 SVG 보드로 내보냅니다.",
                    },
                    {
                        label: "AI & MCP",
                        title: "Flags 전용 MCP 도구 3종",
                        meta: "flags_get · flags_upsert · flags_evaluate",
                        body: "릴리즈 담당 에이전트가 카나리 비율을 조정하거나 특정 사용자의 평가 결과를 실시간으로 시뮬레이션합니다.",
                    },
                ],
            },
            {
                id: "flags-sdk",
                heading: "SDK 플래그 정의 및 평가",
                code: {
                    title: "feature-flags.ts",
                    lang: "typescript",
                    body: `const flags = office.flags("flags-release");

flags.upsertFlag({
  key: "ai.search.v2",
  name: "AI Semantic Search v2",
  kind: "boolean",
  enabled: true,
  defaultValue: false,
  rolloutPercentage: 25,
});

const result = flags.evaluate("ai.search.v2", {
  userId: "usr-42",
  env: "production",
});
console.log(result.value, result.reason);`,
                },
            },
        ],
    },
    {
        slug: "domains/api",
        group: NON_DOC_GROUP_KO,
        badge: "Domain · Contract First",
        title: "API Spec (OpenAPI 3.1)",
        description: "REST 엔드포인트·요청/응답 스키마·인증 규칙을 팀과 AI가 실시간 협업으로 설계하고, OpenAPI 3.1 JSON/YAML 스펙으로 즉시 내보냅니다.",
        editorTarget: "api",
        sections: [
            {
                id: "api-overview",
                heading: "계약 우선(Contract-First) API 협업",
                paragraphs: [
                    "`ApiSpecFacade`는 엔드포인트(`GET`/`POST`/`PUT`/`PATCH`/`DELETE`), 경로 파라미터, 재사용 가능한 데이터 스키마를 CRDT로 관리합니다. 백엔드·프론트엔드·AI 에이전트가 동일한 계약을 실시간 편집하고 린트 검증 후 OpenAPI 3.1 문서를 생성합니다.",
                ],
                cards: [
                    {
                        label: "OPENAPI 3.1",
                        title: "표준 OpenAPI 3.1 내보내기",
                        meta: "api.exportOpenApi()",
                        body: "정의된 엔드포인트와 `components.schemas`를 Swagger UI·코드 생성기에 바로 투입 가능한 OpenAPI 3.1 객체로 변환합니다.",
                    },
                    {
                        label: "CONTRACT LINT",
                        title: "경로·스키마 정합성 검증",
                        meta: "api.lint()",
                        body: "중복된 메서드+경로, 응답 코드 누락, 정의되지 않은 스키마 참조를 사전에 감지합니다.",
                    },
                    {
                        label: "HEADLESS SVG",
                        title: "엔드포인트 카탈로그 프리뷰",
                        meta: "office.renderPreview(id)",
                        body: "HTTP 메서드 배지와 경로 목록을 깔끔한 SVG 프리뷰로 생성합니다.",
                    },
                    {
                        label: "AI & MCP",
                        title: "API Spec 전용 MCP 도구 3종",
                        meta: "api_get · api_upsert_endpoint · api_upsert_schema",
                        body: "AI가 요구사항에서 바로 엔드포인트와 DTO 스키마를 생성하고 기존 계약과의 충돌을 검사합니다.",
                    },
                ],
            },
            {
                id: "api-sdk",
                heading: "SDK 엔드포인트·스키마 정의 및 OpenAPI 내보내기",
                code: {
                    title: "api-contract.ts",
                    lang: "typescript",
                    body: `const api = office.api("api-gateway");
api.setHeader({ title: "Core Gateway API", version: "2.2.0", baseUrl: "https://api.example.com" });

api.upsertSchema({
  name: "HealthStatus",
  fields: [
    { name: "status", type: "string", required: true },
    { name: "uptimeMs", type: "number", required: true },
  ],
});

api.upsertEndpoint({
  id: "ep-health",
  method: "GET",
  path: "/v1/health",
  summary: "Service health probe",
});

const openApiDoc = api.exportOpenApi();`,
                },
            },
        ],
    },
    {
        slug: "domains/timeline",
        group: NON_DOC_GROUP_KO,
        badge: "Domain · Media & Editing",
        title: "Timeline 영상·오디오 타임라인",
        description: "멀티트랙(video/audio/subtitle) 클립과 타임코드 마커를 CRDT로 공동 편집하고, 자막 SRT 파일과 컷리스트(Cutlist)를 자동 생성합니다.",
        editorTarget: "timeline",
        sections: [
            {
                id: "timeline-overview",
                heading: "멀티트랙 컷 편집 및 자막 협업",
                paragraphs: [
                    "`TimelineFacade`는 프레임 레이트(`fps`), 비디오·오디오·자막 트랙, 시간 구간 클립, 리뷰 마커를 구조화된 CRDT 모델로 관리합니다. 타임라인 겹침을 자동 검사하고, 자막 트랙에서 표준 `.srt` 파일을 즉시 추출합니다.",
                ],
                cards: [
                    {
                        label: "SRT & CUTLIST",
                        title: "자막 SRT · 컷리스트 내보내기",
                        meta: "exportSrt() · exportCutlist()",
                        body: "자막 클립을 `HH:MM:SS,mmm` 형식의 표준 SRT로 내보내고, 영상 클립 시퀀스를 컷리스트로 추출합니다.",
                    },
                    {
                        label: "OVERLAP LINT",
                        title: "클립 중첩·음수 구간 검사",
                        meta: "timeline.lint()",
                        body: "같은 트랙 내 시간 구간이 겹치는 클립이나 잘못된 타임코드를 자동으로 탐지합니다.",
                    },
                    {
                        label: "HEADLESS SVG",
                        title: "멀티트랙 타임라인 프리뷰",
                        meta: "office.renderPreview(id)",
                        body: "트랙별 클립 배치와 마커를 시간축 SVG 다이어그램으로 렌더링합니다.",
                    },
                    {
                        label: "AI & MCP",
                        title: "Timeline 전용 MCP 도구 3종",
                        meta: "timeline_get · timeline_add_clip · timeline_add_marker",
                        body: "AI 에이전트가 대본에서 자막 클립을 자동 배치하거나 검수 포인트 마커를 타임코드에 기록합니다.",
                    },
                ],
            },
            {
                id: "timeline-sdk",
                heading: "SDK 트랙·클립 추가 및 SRT 추출",
                code: {
                    title: "timeline-subtitles.ts",
                    lang: "typescript",
                    body: `const tl = office.timeline("tl-product-launch");
tl.setHeader({ title: "v2.2 Launch Video", fps: 30 });

const subTrack = tl.addTrack({ id: "tr-sub", kind: "subtitle", name: "KO Subtitles" });
tl.addClip({
  id: "clip-1",
  trackId: subTrack.id,
  label: "Intro",
  text: "BaroCSS Office v2.2 출시를 소개합니다.",
  startMs: 0,
  durationMs: 3500,
});
tl.addMarker({ id: "mk-1", timeMs: 3500, label: "Demo Cut" });

const srt = tl.exportSrt();
const cutlist = tl.exportCutlist();`,
                },
            },
        ],
    },
    {
        slug: "domains/diagram",
        group: NON_DOC_GROUP_KO,
        badge: "Domain · Architecture",
        title: "Diagram 시스템 아키텍처 다이어그램",
        description: "아키텍처·플로우차트·시퀀스 노드와 연결선을 CRDT로 공동 작성하고, Mermaid 코드 내보내기 및 Headless SVG 렌더링을 지원합니다.",
        editorTarget: "diagram",
        sections: [
            {
                id: "diagram-overview",
                heading: "구조화된 시스템 아키텍처 협업",
                paragraphs: [
                    "`DiagramFacade`는 컴포넌트 노드(서비스, 데이터베이스, 게이트웨이, 액터 등)와 방향성 엣지를 좌표·그룹 메타데이터와 함께 CRDT로 동기화합니다. 문서나 PR에 바로 삽입할 수 있는 Mermaid 문법과 SVG 프리뷰를 제공합니다.",
                ],
                cards: [
                    {
                        label: "MERMAID EXPORT",
                        title: "Mermaid 코드 자동 생성",
                        meta: "diagram.exportMermaid()",
                        body: "현재 노드와 엣지 토폴로지를 GitHub Markdown·Docs에서 즉시 렌더링되는 `flowchart` Mermaid 코드로 변환합니다.",
                    },
                    {
                        label: "TOPOLOGY LINT",
                        title: "끊어진 엣지·중복 ID 검사",
                        meta: "diagram.lint()",
                        body: "존재하지 않는 노드를 참조하는 엣지나 라벨 누락 요소를 자동으로 리포트합니다.",
                    },
                    {
                        label: "HEADLESS SVG",
                        title: "아키텍처 SVG 프리뷰",
                        meta: "office.renderPreview(id)",
                        body: "노드 그룹과 화살표 연결선을 벡터 SVG로 렌더링해 디자인 문서에 삽입합니다.",
                    },
                    {
                        label: "AI & MCP",
                        title: "Diagram 전용 MCP 도구 3종",
                        meta: "diagram_get · diagram_add_node · diagram_connect",
                        body: "코드베이스를 분석한 AI 에이전트가 서비스 토폴로지 다이어그램을 자동으로 생성·갱신합니다.",
                    },
                ],
            },
            {
                id: "diagram-sdk",
                heading: "SDK 아키텍처 노드 연결 및 Mermaid 내보내기",
                code: {
                    title: "system-diagram.ts",
                    lang: "typescript",
                    body: `const diag = office.diagram("diag-system-arch");
diag.setHeader({ title: "CRDT Sync Architecture", direction: "LR" });

const client = diag.addNode({ id: "web", label: "Web Client", shape: "rect" });
const hub = diag.addNode({ id: "hub", label: "CRDT Sync Hub", shape: "hexagon" });
const db = diag.addNode({ id: "db", label: "SQLite / Postgres", shape: "cylinder" });

diag.connect(client.id, hub.id, { label: "WebSocket" });
diag.connect(hub.id, db.id, { label: "Persist" });

const mermaid = diag.exportMermaid();`,
                },
            },
        ],
    },
    {
        slug: "domains/dashboard",
        group: NON_DOC_GROUP_KO,
        badge: "Domain · Live Telemetry",
        title: "Dashboard 실시간 KPI 대시보드",
        description: "KPI 카드·차트·테이블 위젯을 그리드 레이아웃으로 구성하고, 워크스페이스 내 SheetUnit 셀 수식과 실시간 바인딩(`resolveWidgets()`)해 경영·운영 지표를 모니터링합니다.",
        editorTarget: "dashboard",
        sections: [
            {
                id: "dashboard-overview",
                heading: "시트 데이터와 살아있는 KPI 대시보드",
                paragraphs: [
                    "`DashboardFacade`는 `kpi`, `bar`, `line`, `table`, `status` 위젯의 그리드 좌표와 데이터 소스를 CRDT로 관리합니다. `resolveWidgets()`를 호출하면 연결된 `SheetUnit`의 최신 계산 결과를 자동으로 끌어와 대시보드 수치를 갱신합니다.",
                ],
                cards: [
                    {
                        label: "LIVE BINDING",
                        title: "SheetUnit 실시간 값 해석",
                        meta: "dashboard.resolveWidgets()",
                        body: "위젯이 참조하는 시트 셀·범위 값을 실시간으로 평가해 별도 ETL 없이 최신 지표를 표시합니다.",
                    },
                    {
                        label: "LAYOUT LINT",
                        title: "그리드 겹침·바인딩 오류 검사",
                        meta: "dashboard.lint()",
                        body: "위젯 좌표 충돌이나 잘못된 시트 참조를 사전에 감지합니다.",
                    },
                    {
                        label: "HEADLESS SVG",
                        title: "스냅샷 리포트 SVG 생성",
                        meta: "office.renderPreview(id)",
                        body: "주간 리포트·이메일 요약용 KPI 대시보드 SVG 이미지를 헤드리스 환경에서 생성합니다.",
                    },
                    {
                        label: "AI & MCP",
                        title: "Dashboard 전용 MCP 도구 3종",
                        meta: "dashboard_get · dashboard_upsert_widget · dashboard_remove_widget",
                        body: "AI 에이전트가 운영 지표를 분석해 새 KPI 카드나 차트 위젯을 대시보드에 즉시 배치합니다.",
                    },
                ],
            },
            {
                id: "dashboard-sdk",
                heading: "SDK 위젯 배치 및 실시간 지표 해석",
                code: {
                    title: "kpi-dashboard.ts",
                    lang: "typescript",
                    body: `const dash = office.dashboard("dash-exec-kpi");
dash.setHeader({ title: "Executive KPI Overview", columns: 12 });

dash.upsertWidget({
  id: "w-mrr",
  kind: "kpi",
  title: "Monthly Recurring Revenue",
  col: 0,
  row: 0,
  colSpan: 4,
  rowSpan: 2,
  value: "$142,800",
  trend: "+18.4%",
});

const resolved = dash.resolveWidgets();
console.log(resolved.length, dash.lint());`,
                },
            },
        ],
    },
    {
        slug: "domains/design",
        group: NON_DOC_GROUP_KO,
        badge: "Domain · UI & Tokens",
        title: "Design UI 프레임 & 디자인 토큰",
        description: "아트보드 프레임·벡터/텍스트 레이어와 디자인 토큰(색상·타이포·간격)을 CRDT로 공동 편집하고, CSS Custom Properties와 SVG를 즉시 내보냅니다.",
        editorTarget: "design",
        sections: [
            {
                id: "design-overview",
                heading: "코드와 동기화되는 디자인 시스템",
                paragraphs: [
                    "`DesignFacade`는 반응형 프레임(`frame`), 계층 레이어(`rect`, `text`, `ellipse`, `button`), 시맨틱 디자인 토큰을 CRDT로 통합 관리합니다. 디자이너와 개발자·AI가 같은 캔버스에서 UI를 다듬고 `exportCssTokens()`·`exportSvg()`로 곧바로 코드에 반영합니다.",
                ],
                cards: [
                    {
                        label: "CSS TOKENS",
                        title: "CSS 변수 자동 내보내기",
                        meta: "design.exportCssTokens()",
                        body: "정의된 색상·간격·반경 토큰을 `:root { --token: value; }` CSS 파일로 즉시 생성합니다.",
                    },
                    {
                        label: "VECTOR SVG",
                        title: "프레임 단위 SVG 내보내기",
                        meta: "design.exportSvg(frameId)",
                        body: "특정 아트보드 프레임을 깔끔한 벡터 SVG로 추출해 문서나 프로토타입에 삽입합니다.",
                    },
                    {
                        label: "DESIGN LINT",
                        title: "토큰 미사용·영역 이탈 검사",
                        meta: "design.lint()",
                        body: "프레임 밖으로 벗어난 레이어나 유효하지 않은 토큰 참조를 자동으로 점검합니다.",
                    },
                    {
                        label: "AI & MCP",
                        title: "Design 전용 MCP 도구 3종",
                        meta: "design_get · design_add_frame · design_add_layer",
                        body: "AI가 요구사항을 바탕으로 와이어프레임 아트보드와 컴포넌트 레이어를 빠르게 스케치합니다.",
                    },
                ],
            },
            {
                id: "design-sdk",
                heading: "SDK 프레임·토큰 생성 및 CSS/SVG 내보내기",
                code: {
                    title: "design-tokens.ts",
                    lang: "typescript",
                    body: `const design = office.design("design-ui-kit");
design.setHeader({ title: "BaroCSS UI Kit" });

design.upsertToken({ name: "color-primary", kind: "color", value: "#09090b" });
const frame = design.addFrame({ id: "fr-hero", name: "Hero Screen", width: 1280, height: 720 });
design.addLayer(frame.id, {
  id: "ly-title",
  kind: "text",
  name: "Headline",
  x: 64,
  y: 80,
  width: 600,
  height: 56,
  text: "Collaborative Workspace",
});

const cssVars = design.exportCssTokens();
const svg = design.exportSvg(frame.id);`,
                },
            },
        ],
    },
    {
        slug: "domains/issue",
        group: NON_DOC_GROUP_KO,
        badge: "Domain · Agile & Sprints",
        title: "Issue Tracker 스프린트 이슈 보드",
        description: "백로그·스프린트·칸반 상태 전환(`moveStatus()`)과 우선순위·담당자를 CRDT로 공동 관리하고, 릴리즈 노트용 Markdown 리포트를 자동 생성합니다.",
        editorTarget: "issue",
        sections: [
            {
                id: "issue-overview",
                heading: "실시간 스프린트 계획과 이슈 추적",
                paragraphs: [
                    "`IssueTrackerFacade`는 스프린트 주기와 이슈(`backlog`, `todo`, `in_progress`, `in_review`, `done`), 우선순위(`urgent`–`low`), 스토리 포인트를 CRDT로 관리합니다. 개발자와 AI 코딩 에이전트가 작업 진행 상태를 실시간으로 동기화합니다.",
                ],
                cards: [
                    {
                        label: "KANBAN FLOW",
                        title: "원자적 상태 전환",
                        meta: "issue.moveStatus(id, status)",
                        body: "이슈의 상태 컬럼을 안전하게 이동하며 동시 편집 시에도 마지막 상태가 일관되게 수렴합니다.",
                    },
                    {
                        label: "MARKDOWN REPORT",
                        title: "스프린트 Markdown 내보내기",
                        meta: "issue.exportMarkdown()",
                        body: "상태·우선순위별로 정리된 스프린트 현황 문서를 Markdown으로 추출해 PR·위키에 공유합니다.",
                    },
                    {
                        label: "BACKLOG LINT",
                        title: "담당자·스프린트 정합성 검사",
                        meta: "issue.lint()",
                        body: "진행 중인데 담당자가 없는 이슈나 존재하지 않는 스프린트 참조를 자동으로 진단합니다.",
                    },
                    {
                        label: "AI & MCP",
                        title: "Issue 전용 MCP 도구 3종",
                        meta: "issue_get · issue_upsert · issue_move_status",
                        body: "코딩 에이전트가 작업 시작 시 `in_progress`로, PR 머지 후 `done`으로 상태를 자동 업데이트합니다.",
                    },
                ],
            },
            {
                id: "issue-sdk",
                heading: "SDK 스프린트·이슈 관리 및 Markdown 추출",
                code: {
                    title: "sprint-issues.ts",
                    lang: "typescript",
                    body: `const tracker = office.issue("issue-sprint-q4");
tracker.upsertSprint({ id: "sp-q4", name: "Q4 Release Sprint", status: "active" });

tracker.upsertIssue({
  id: "ISS-101",
  title: "MCP Progressive Disclosure 문서화",
  status: "todo",
  priority: "high",
  sprintId: "sp-q4",
  assignee: "minji",
});

tracker.moveStatus("ISS-101", "in_progress");
const reportMd = tracker.exportMarkdown();`,
                },
            },
        ],
    },
    {
        slug: "domains/schedule",
        group: NON_DOC_GROUP_KO,
        badge: "Domain · Planning & Gantt",
        title: "Schedule 일정 및 간트 로드맵",
        description: "마일스톤·작업 기간·선행 의존성(dependencies)을 CRDT로 공동 계획하고, 캘린더 앱에 바로 가져올 수 있는 표준 iCalendar(`.ics`) 파일을 내보냅니다.",
        editorTarget: "schedule",
        sections: [
            {
                id: "schedule-overview",
                heading: "의존성 기반 마일스톤과 캘린더 연동",
                paragraphs: [
                    "`ScheduleFacade`는 작업 항목의 시작·종료 날짜, 진행률, 담당자, 선행 작업 ID(`dependsOn`)를 CRDT로 동기화합니다. 일정 역전이나 순환 의존성을 린트로 검사하고, Google Calendar·Apple Calendar에서 열리는 `.ics` 파일로 내보냅니다.",
                ],
                cards: [
                    {
                        label: "ICALENDAR (.ICS)",
                        title: "표준 ICS 캘린더 내보내기",
                        meta: "schedule.exportIcs()",
                        body: "모든 마일스톤과 작업 일정을 RFC 5545 호환 `VCALENDAR`/`VEVENT` 문자열로 생성합니다.",
                    },
                    {
                        label: "DEPENDENCY LINT",
                        title: "일정 역전·순환 의존성 탐지",
                        meta: "schedule.lint()",
                        body: "종료일이 시작일보다 빠른 항목이나 선행 작업보다 먼저 시작하는 일정 충돌을 찾아냅니다.",
                    },
                    {
                        label: "HEADLESS SVG",
                        title: "간트 로드맵 SVG 프리뷰",
                        meta: "office.renderPreview(id)",
                        body: "타임라인 바 차트와 마일스톤 다이아몬드를 SVG로 렌더링해 경영 보고서에 첨부합니다.",
                    },
                    {
                        label: "AI & MCP",
                        title: "Schedule 전용 MCP 도구 3종",
                        meta: "schedule_get · schedule_upsert_item · schedule_remove_item",
                        body: "AI 프로젝트 매니저가 스프린트 지연에 맞춰 후속 마일스톤 일정을 자동으로 재조정합니다.",
                    },
                ],
            },
            {
                id: "schedule-sdk",
                heading: "SDK 일정 항목 구성 및 ICS 내보내기",
                code: {
                    title: "release-schedule.ts",
                    lang: "typescript",
                    body: `const sched = office.schedule("schedule-release");
sched.setHeader({ title: "v2.2 Release Roadmap" });

sched.upsertItem({
  id: "ms-design",
  title: "설계 및 프로토타입",
  startDate: "2026-12-01",
  endDate: "2026-12-05",
  progress: 100,
});

sched.upsertItem({
  id: "ms-launch",
  title: "GA 릴리즈 배포",
  startDate: "2026-12-06",
  endDate: "2026-12-08",
  dependsOn: ["ms-design"],
  progress: 50,
});

const ics = sched.exportIcs();`,
                },
            },
        ],
    },
];

export const NON_DOC_PAGES_EN: DocPage[] = [
    {
        slug: "domains/workflow",
        group: NON_DOC_GROUP_EN,
        badge: "Domain · DAG Automation",
        title: "Workflow Automation",
        description: "Co-author CI/CD, approval, and webhook pipelines as a CRDT-backed DAG with cycle linting, Pipeline YAML export, and headless SVG previews.",
        editorTarget: "workflow",
        sections: [
            {
                id: "workflow-overview",
                heading: "Core capabilities & CRDT graph model",
                paragraphs: [
                    "`WorkflowFacade` stores typed nodes (`trigger`, `action`, `condition`, `approval`, `parallel`) and conditional edges inside a conflict-free CRDT graph. Run `topologicalOrder()` and `lint()` to verify execution order before exporting to YAML.",
                ],
                cards: [
                    {
                        label: "DAG LINT",
                        title: "Cycle & Orphan Detection",
                        meta: "workflow.lint()",
                        body: "Detects graph cycles, missing trigger nodes, and disconnected steps before pipelines reach production.",
                    },
                    {
                        label: "YAML EXPORT",
                        title: "Pipeline YAML Export",
                        meta: "workflow.exportPipelineYaml()",
                        body: "Serializes the collaborative DAG into clean YAML ready for GitHub Actions or CI runners.",
                    },
                    {
                        label: "HEADLESS SVG",
                        title: "Visual SVG Preview",
                        meta: "office.renderPreview(id)",
                        body: "Renders the node-and-edge layout to SVG in Node.js without a browser for PR comments or notifications.",
                    },
                    {
                        label: "AI & MCP",
                        title: "3 Dedicated Workflow MCP Tools",
                        meta: "workflow_get · workflow_add_node · workflow_connect",
                        body: "Agents can inspect pipelines, add test/deploy steps, and wire conditional edges directly.",
                    },
                ],
            },
            {
                id: "workflow-sdk",
                heading: "Programmatic DAG & YAML export",
                code: {
                    title: "workflow-pipeline.ts",
                    lang: "typescript",
                    body: `const wf = office.workflow("wf-ci-pipeline");
wf.setHeader({ title: "Production Canary Deploy", version: "1.0.0" });

const trigger = wf.addNode({ id: "n-push", kind: "trigger", label: "Git Push (main)" });
const test = wf.addNode({ id: "n-test", kind: "action", label: "Run Vitest & E2E" });
const deploy = wf.addNode({ id: "n-deploy", kind: "action", label: "Canary 10% Rollout" });

wf.connect(trigger.id, test.id);
wf.connect(test.id, deploy.id, { label: "on pass" });

console.log(wf.topologicalOrder(), wf.lint());
const yaml = wf.exportPipelineYaml();`,
                },
            },
        ],
    },
    {
        slug: "domains/flags",
        group: NON_DOC_GROUP_EN,
        badge: "Domain · Progressive Delivery",
        title: "Feature Flags",
        description: "Manage per-environment rollouts and targeting rules in a shared CRDT unit with deterministic evaluation (`evaluate()`) and lint diagnostics.",
        editorTarget: "flags",
        sections: [
            {
                id: "flags-overview",
                heading: "Progressive rollout & deterministic evaluation",
                paragraphs: [
                    "`FlagsFacade` models boolean, string, number, and JSON feature flags alongside percentage rollouts (0–100%) and user targeting rules. `evaluate(key, context)` produces consistent bucketing for any `userId`.",
                ],
                cards: [
                    {
                        label: "EVALUATOR",
                        title: "Deterministic Bucketing",
                        meta: "flags.evaluate(key, ctx)",
                        body: "Evaluates kill switches, targeting rules, and percentage rollouts consistently across clients and servers.",
                    },
                    {
                        label: "LINT",
                        title: "Rule Consistency Checks",
                        meta: "flags.lint()",
                        body: "Flags invalid rollout percentages, conflicting rules, and undocumented flags automatically.",
                    },
                    {
                        label: "HEADLESS SVG",
                        title: "Flag Matrix Preview",
                        meta: "office.renderPreview(id)",
                        body: "Generates an SVG summary of flag states and rollout gauges for release reviews.",
                    },
                    {
                        label: "AI & MCP",
                        title: "3 Dedicated Flags MCP Tools",
                        meta: "flags_get · flags_upsert · flags_evaluate",
                        body: "Release agents can safely dial canary percentages or simulate evaluations for specific cohorts.",
                    },
                ],
            },
            {
                id: "flags-sdk",
                heading: "Defining and evaluating feature flags",
                code: {
                    title: "feature-flags.ts",
                    lang: "typescript",
                    body: `const flags = office.flags("flags-release");

flags.upsertFlag({
  key: "ai.search.v2",
  name: "AI Semantic Search v2",
  kind: "boolean",
  enabled: true,
  defaultValue: false,
  rolloutPercentage: 25,
});

const result = flags.evaluate("ai.search.v2", {
  userId: "usr-42",
  env: "production",
});
console.log(result.value, result.reason);`,
                },
            },
        ],
    },
    {
        slug: "domains/api",
        group: NON_DOC_GROUP_EN,
        badge: "Domain · Contract First",
        title: "API Spec (OpenAPI 3.1)",
        description: "Design REST endpoints and reusable schemas collaboratively in real time, lint contracts, and export standards-compliant OpenAPI 3.1 specs.",
        editorTarget: "api",
        sections: [
            {
                id: "api-overview",
                heading: "Contract-first API collaboration",
                paragraphs: [
                    "`ApiSpecFacade` keeps HTTP endpoints, request/response payloads, and shared schemas in a CRDT workspace unit so backend, frontend, and AI agents stay aligned and export OpenAPI 3.1 documents on demand.",
                ],
                cards: [
                    {
                        label: "OPENAPI 3.1",
                        title: "OpenAPI 3.1 Export",
                        meta: "api.exportOpenApi()",
                        body: "Produces a standard OpenAPI 3.1 document with `paths` and `components.schemas` ready for codegen.",
                    },
                    {
                        label: "CONTRACT LINT",
                        title: "Schema & Route Validation",
                        meta: "api.lint()",
                        body: "Catches duplicate method+path pairs, missing responses, and unresolved schema references.",
                    },
                    {
                        label: "HEADLESS SVG",
                        title: "Endpoint Catalog Preview",
                        meta: "office.renderPreview(id)",
                        body: "Renders HTTP method badges and endpoint tables into crisp SVG previews.",
                    },
                    {
                        label: "AI & MCP",
                        title: "3 Dedicated API MCP Tools",
                        meta: "api_get · api_upsert_endpoint · api_upsert_schema",
                        body: "Agents can scaffold endpoints and DTO schemas straight from product specs.",
                    },
                ],
            },
            {
                id: "api-sdk",
                heading: "Authoring endpoints & exporting OpenAPI 3.1",
                code: {
                    title: "api-contract.ts",
                    lang: "typescript",
                    body: `const api = office.api("api-gateway");
api.setHeader({ title: "Core Gateway API", version: "2.2.0", baseUrl: "https://api.example.com" });

api.upsertSchema({
  name: "HealthStatus",
  fields: [
    { name: "status", type: "string", required: true },
    { name: "uptimeMs", type: "number", required: true },
  ],
});

api.upsertEndpoint({
  id: "ep-health",
  method: "GET",
  path: "/v1/health",
  summary: "Service health probe",
});

const openApiDoc = api.exportOpenApi();`,
                },
            },
        ],
    },
    {
        slug: "domains/timeline",
        group: NON_DOC_GROUP_EN,
        badge: "Domain · Media & Editing",
        title: "Timeline & Cutlist",
        description: "Collaborate on multi-track video, audio, and subtitle clips with timecode markers, overlap linting, and instant SRT & Cutlist export.",
        editorTarget: "timeline",
        sections: [
            {
                id: "timeline-overview",
                heading: "Multi-track editing & subtitle sync",
                paragraphs: [
                    "`TimelineFacade` models frame rates (`fps`), typed tracks (`video`, `audio`, `subtitle`), timed clips, and review markers inside a CRDT unit. Export standard `.srt` subtitles or edit cutlists in one call.",
                ],
                cards: [
                    {
                        label: "SRT & CUTLIST",
                        title: "Subtitle SRT & Cutlist Export",
                        meta: "exportSrt() · exportCutlist()",
                        body: "Generates standard `HH:MM:SS,mmm` SRT caption files and ordered video cutlists directly from tracks.",
                    },
                    {
                        label: "OVERLAP LINT",
                        title: "Clip Overlap Diagnostics",
                        meta: "timeline.lint()",
                        body: "Detects overlapping clips on the same track and invalid time ranges automatically.",
                    },
                    {
                        label: "HEADLESS SVG",
                        title: "Multi-track Timeline Preview",
                        meta: "office.renderPreview(id)",
                        body: "Renders track lanes, clip durations, and markers as a clean time-axis SVG.",
                    },
                    {
                        label: "AI & MCP",
                        title: "3 Dedicated Timeline MCP Tools",
                        meta: "timeline_get · timeline_add_clip · timeline_add_marker",
                        body: "Agents can place timed subtitle clips from scripts or drop review markers at key timestamps.",
                    },
                ],
            },
            {
                id: "timeline-sdk",
                heading: "Adding tracks, clips, and exporting SRT",
                code: {
                    title: "timeline-subtitles.ts",
                    lang: "typescript",
                    body: `const tl = office.timeline("tl-product-launch");
tl.setHeader({ title: "v2.2 Launch Video", fps: 30 });

const subTrack = tl.addTrack({ id: "tr-sub", kind: "subtitle", name: "EN Subtitles" });
tl.addClip({
  id: "clip-1",
  trackId: subTrack.id,
  label: "Intro",
  text: "Introducing BaroCSS Office v2.2.",
  startMs: 0,
  durationMs: 3500,
});
tl.addMarker({ id: "mk-1", timeMs: 3500, label: "Demo Cut" });

const srt = tl.exportSrt();
const cutlist = tl.exportCutlist();`,
                },
            },
        ],
    },
    {
        slug: "domains/diagram",
        group: NON_DOC_GROUP_EN,
        badge: "Domain · Architecture",
        title: "System Diagrams",
        description: "Co-edit architecture, flowchart, and topology diagrams in CRDT state with Mermaid export, lint checks, and headless SVG rendering.",
        editorTarget: "diagram",
        sections: [
            {
                id: "diagram-overview",
                heading: "Structured architecture diagrams",
                paragraphs: [
                    "`DiagramFacade` synchronizes typed nodes (services, databases, queues, actors) and directed edges in real time. Convert any diagram into GitHub-ready Mermaid syntax or headless SVG.",
                ],
                cards: [
                    {
                        label: "MERMAID EXPORT",
                        title: "Mermaid Flowchart Export",
                        meta: "diagram.exportMermaid()",
                        body: "Outputs clean `flowchart` Mermaid syntax ready for READMEs, RFCs, and PR descriptions.",
                    },
                    {
                        label: "TOPOLOGY LINT",
                        title: "Dangling Edge Checks",
                        meta: "diagram.lint()",
                        body: "Reports edges pointing to missing nodes and unlabeled connections automatically.",
                    },
                    {
                        label: "HEADLESS SVG",
                        title: "Vector Diagram Preview",
                        meta: "office.renderPreview(id)",
                        body: "Generates crisp vector SVG diagrams in headless environments.",
                    },
                    {
                        label: "AI & MCP",
                        title: "3 Dedicated Diagram MCP Tools",
                        meta: "diagram_get · diagram_add_node · diagram_connect",
                        body: "Agents can map codebase architecture directly into live collaborative diagrams.",
                    },
                ],
            },
            {
                id: "diagram-sdk",
                heading: "Building architecture graphs & exporting Mermaid",
                code: {
                    title: "system-diagram.ts",
                    lang: "typescript",
                    body: `const diag = office.diagram("diag-system-arch");
diag.setHeader({ title: "CRDT Sync Architecture", direction: "LR" });

const client = diag.addNode({ id: "web", label: "Web Client", shape: "rect" });
const hub = diag.addNode({ id: "hub", label: "CRDT Sync Hub", shape: "hexagon" });
const db = diag.addNode({ id: "db", label: "SQLite / Postgres", shape: "cylinder" });

diag.connect(client.id, hub.id, { label: "WebSocket" });
diag.connect(hub.id, db.id, { label: "Persist" });

const mermaid = diag.exportMermaid();`,
                },
            },
        ],
    },
    {
        slug: "domains/dashboard",
        group: NON_DOC_GROUP_EN,
        badge: "Domain · Live Telemetry",
        title: "Live KPI Dashboard",
        description: "Compose grid-based KPI cards, charts, and status widgets bound live to SheetUnit formulas via `resolveWidgets()`.",
        editorTarget: "dashboard",
        sections: [
            {
                id: "dashboard-overview",
                heading: "Live-bound executive & ops dashboards",
                paragraphs: [
                    "`DashboardFacade` manages `kpi`, `bar`, `line`, `table`, and `status` widgets on a collaborative 12-column grid. `resolveWidgets()` evaluates linked `SheetUnit` references so metrics stay live without external ETL pipelines.",
                ],
                cards: [
                    {
                        label: "LIVE BINDING",
                        title: "SheetUnit Formula Resolution",
                        meta: "dashboard.resolveWidgets()",
                        body: "Pulls calculated cell values straight from workspace sheets into KPI and chart widgets.",
                    },
                    {
                        label: "LAYOUT LINT",
                        title: "Grid Overlap & Binding Lint",
                        meta: "dashboard.lint()",
                        body: "Detects overlapping widget coordinates and broken sheet references early.",
                    },
                    {
                        label: "HEADLESS SVG",
                        title: "Report Snapshot SVG",
                        meta: "office.renderPreview(id)",
                        body: "Renders KPI cards and charts to SVG for automated weekly reports.",
                    },
                    {
                        label: "AI & MCP",
                        title: "3 Dedicated Dashboard MCP Tools",
                        meta: "dashboard_get · dashboard_upsert_widget · dashboard_remove_widget",
                        body: "Agents can add or rearrange KPI widgets automatically as new metrics are tracked.",
                    },
                ],
            },
            {
                id: "dashboard-sdk",
                heading: "Placing widgets & resolving live values",
                code: {
                    title: "kpi-dashboard.ts",
                    lang: "typescript",
                    body: `const dash = office.dashboard("dash-exec-kpi");
dash.setHeader({ title: "Executive KPI Overview", columns: 12 });

dash.upsertWidget({
  id: "w-mrr",
  kind: "kpi",
  title: "Monthly Recurring Revenue",
  col: 0,
  row: 0,
  colSpan: 4,
  rowSpan: 2,
  value: "$142,800",
  trend: "+18.4%",
});

const resolved = dash.resolveWidgets();
console.log(resolved.length, dash.lint());`,
                },
            },
        ],
    },
    {
        slug: "domains/design",
        group: NON_DOC_GROUP_EN,
        badge: "Domain · UI & Tokens",
        title: "UI Design & Tokens",
        description: "Co-edit artboard frames, vector/text layers, and semantic design tokens in CRDT state with instant CSS Custom Properties and SVG export.",
        editorTarget: "design",
        sections: [
            {
                id: "design-overview",
                heading: "Code-synced design systems",
                paragraphs: [
                    "`DesignFacade` unifies responsive artboard frames, layered primitives, and semantic tokens (color, typography, spacing) in a single collaborative unit. Export `:root` CSS variables or frame SVGs directly into your repository.",
                ],
                cards: [
                    {
                        label: "CSS TOKENS",
                        title: "CSS Custom Properties Export",
                        meta: "design.exportCssTokens()",
                        body: "Generates ready-to-import `:root` CSS variables from your semantic design tokens.",
                    },
                    {
                        label: "VECTOR SVG",
                        title: "Per-Frame SVG Export",
                        meta: "design.exportSvg(frameId)",
                        body: "Exports any artboard frame as clean vector SVG for specs or prototypes.",
                    },
                    {
                        label: "DESIGN LINT",
                        title: "Bounds & Token Hygiene",
                        meta: "design.lint()",
                        body: "Detects layers overflowing artboard bounds and broken token references.",
                    },
                    {
                        label: "AI & MCP",
                        title: "3 Dedicated Design MCP Tools",
                        meta: "design_get · design_add_frame · design_add_layer",
                        body: "Agents can sketch wireframe screens and populate component layers programmatically.",
                    },
                ],
            },
            {
                id: "design-sdk",
                heading: "Creating frames, tokens, and exporting CSS/SVG",
                code: {
                    title: "design-tokens.ts",
                    lang: "typescript",
                    body: `const design = office.design("design-ui-kit");
design.setHeader({ title: "BaroCSS UI Kit" });

design.upsertToken({ name: "color-primary", kind: "color", value: "#09090b" });
const frame = design.addFrame({ id: "fr-hero", name: "Hero Screen", width: 1280, height: 720 });
design.addLayer(frame.id, {
  id: "ly-title",
  kind: "text",
  name: "Headline",
  x: 64,
  y: 80,
  width: 600,
  height: 56,
  text: "Collaborative Workspace",
});

const cssVars = design.exportCssTokens();
const svg = design.exportSvg(frame.id);`,
                },
            },
        ],
    },
    {
        slug: "domains/issue",
        group: NON_DOC_GROUP_EN,
        badge: "Domain · Agile & Sprints",
        title: "Issue Tracker & Sprints",
        description: "Manage backlogs, sprints, and Kanban status transitions (`moveStatus()`) in real time with Markdown status report export.",
        editorTarget: "issue",
        sections: [
            {
                id: "issue-overview",
                heading: "Real-time sprint planning & issue tracking",
                paragraphs: [
                    "`IssueTrackerFacade` synchronizes sprints, issues (`backlog`, `todo`, `in_progress`, `in_review`, `done`), priorities, and assignees in CRDT state so humans and coding agents share one live board.",
                ],
                cards: [
                    {
                        label: "KANBAN FLOW",
                        title: "Atomic Status Transitions",
                        meta: "issue.moveStatus(id, status)",
                        body: "Moves issues across workflow columns cleanly even under concurrent edits.",
                    },
                    {
                        label: "MARKDOWN REPORT",
                        title: "Sprint Markdown Export",
                        meta: "issue.exportMarkdown()",
                        body: "Generates structured Markdown sprint summaries grouped by status and priority.",
                    },
                    {
                        label: "BACKLOG LINT",
                        title: "Sprint & Assignee Checks",
                        meta: "issue.lint()",
                        body: "Highlights active issues missing assignees or referencing unknown sprints.",
                    },
                    {
                        label: "AI & MCP",
                        title: "3 Dedicated Issue MCP Tools",
                        meta: "issue_get · issue_upsert · issue_move_status",
                        body: "Coding agents can move tickets to `in_progress` when starting work and `done` once merged.",
                    },
                ],
            },
            {
                id: "issue-sdk",
                heading: "Managing sprints, issues, and Markdown reports",
                code: {
                    title: "sprint-issues.ts",
                    lang: "typescript",
                    body: `const tracker = office.issue("issue-sprint-q4");
tracker.upsertSprint({ id: "sp-q4", name: "Q4 Release Sprint", status: "active" });

tracker.upsertIssue({
  id: "ISS-101",
  title: "Document MCP Progressive Disclosure",
  status: "todo",
  priority: "high",
  sprintId: "sp-q4",
  assignee: "minji",
});

tracker.moveStatus("ISS-101", "in_progress");
const reportMd = tracker.exportMarkdown();`,
                },
            },
        ],
    },
    {
        slug: "domains/schedule",
        group: NON_DOC_GROUP_EN,
        badge: "Domain · Planning & Gantt",
        title: "Schedule & Gantt Roadmap",
        description: "Plan milestones, task durations, and task dependencies collaboratively in CRDT state and export RFC 5545 iCalendar (`.ics`) feeds.",
        editorTarget: "schedule",
        sections: [
            {
                id: "schedule-overview",
                heading: "Dependency-aware roadmaps & calendar sync",
                paragraphs: [
                    "`ScheduleFacade` stores dated tasks, milestones, completion percentages, and `dependsOn` links in CRDT state. Catch date inversions with `lint()` and export standard `.ics` files for any calendar client.",
                ],
                cards: [
                    {
                        label: "ICALENDAR (.ICS)",
                        title: "Standard ICS Export",
                        meta: "schedule.exportIcs()",
                        body: "Exports milestones and tasks as RFC 5545 `VCALENDAR`/`VEVENT` entries for Google or Apple Calendar.",
                    },
                    {
                        label: "DEPENDENCY LINT",
                        title: "Schedule Conflict Detection",
                        meta: "schedule.lint()",
                        body: "Detects inverted start/end dates, cyclic dependencies, and items starting before predecessors finish.",
                    },
                    {
                        label: "HEADLESS SVG",
                        title: "Gantt Roadmap Preview",
                        meta: "office.renderPreview(id)",
                        body: "Renders Gantt bars and milestone markers to SVG for executive status updates.",
                    },
                    {
                        label: "AI & MCP",
                        title: "3 Dedicated Schedule MCP Tools",
                        meta: "schedule_get · schedule_upsert_item · schedule_remove_item",
                        body: "Project planning agents can shift downstream milestones automatically when timelines change.",
                    },
                ],
            },
            {
                id: "schedule-sdk",
                heading: "Scheduling milestones & exporting ICS",
                code: {
                    title: "release-schedule.ts",
                    lang: "typescript",
                    body: `const sched = office.schedule("schedule-release");
sched.setHeader({ title: "v2.2 Release Roadmap" });

sched.upsertItem({
  id: "ms-design",
  title: "Design & Prototype",
  startDate: "2026-12-01",
  endDate: "2026-12-05",
  progress: 100,
});

sched.upsertItem({
  id: "ms-launch",
  title: "GA Release Rollout",
  startDate: "2026-12-06",
  endDate: "2026-12-08",
  dependsOn: ["ms-design"],
  progress: 50,
});

const ics = sched.exportIcs();`,
                },
            },
        ],
    },
];
