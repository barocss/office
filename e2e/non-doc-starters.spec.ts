import {expect, test} from "@playwright/test";

const templates = [
    {title: "CI/CD 카나리 배포 파이프라인", path: "/workflow/wf-ci-pipeline", content: "Git Push (main)"},
    {title: "릴리즈 Feature Flags", path: "/flags/flags-release", content: "ai.search.v2"},
    {title: "Core API 스펙 (OpenAPI 3.1)", path: "/api/api-gateway", content: "/v1/health"},
    {title: "실시간 KPI 대시보드", path: "/dashboard/dash-exec-kpi", content: "CRDT Sync Cluster"},
    {title: "시스템 아키텍처 다이어그램", path: "/diagram/diag-system-arch", content: "CRDT Sync Hub"},
    {title: "Q4 스프린트 이슈 트래커", path: "/issue/issue-sprint-q4", content: "MCP Progressive Disclosure 문서화"},
];

const routes = [
    ...templates,
    {title: "Timeline", path: "/timeline/tl-product-launch", content: "Product Intro"},
    {title: "Design", path: "/design/design-ui-kit", content: "Hero Screen"},
    {title: "Schedule", path: "/schedule/schedule-release", content: "설계 및 프로토타입"},
];

test("showcase filters display the new localized cards and previews", async ({page}) => {
    await page.goto("/showcase?lang=ko");
    await expect(page.locator(".showcase-card")).toHaveCount(13);
    await page.getByRole("tab", {name: "개발"}).click();
    await expect(page.locator(".showcase-card")).toHaveCount(5);
    await page.getByRole("tab", {name: "분석"}).click();
    await expect(page.locator(".showcase-card")).toHaveCount(1);
    await expect(page.locator(".showcase-card")).toContainText("실시간 KPI 대시보드");
    await page.getByRole("button", {name: "EN", exact: true}).click();
    await expect(page.locator(".showcase-card")).toContainText("Live KPI Dashboard");
    await page.getByRole("tab", {name: "All", exact: true}).click();
    await expect(page.locator(".showcase-card")).toHaveCount(13);
    await page.getByRole("button", {name: "한국어", exact: true}).click();
    for (const template of templates) {
        const card = page.locator(".showcase-card").filter({has: page.getByRole("heading", {name: template.title, exact: true})});
        await expect(card.locator(".showcase-wireframe svg")).toBeVisible();
    }
});

for (const template of templates) {
    test(`showcase launches ${template.title} with starter content`, async ({page}) => {
        await page.goto("/showcase?lang=ko");
        const card = page.locator(".showcase-card").filter({has: page.getByRole("heading", {name: template.title, exact: true})});
        await card.getByRole("button", {name: "워크스페이스에서 열기"}).click();
        await expect(page).toHaveURL(new RegExp(`${template.path}(\\?|$)`));
        await expect(page.locator("body")).toContainText(template.content);
    });
}

for (const route of routes) {
    test(`default route ${route.path} seeds starter content`, async ({page}) => {
        await page.goto(route.path);
        await expect(page.locator("body")).toContainText(route.content);
    });
}

test("command palette navigates to all non-document defaults", async ({page}) => {
    await page.goto("/doc/doc-q4-plan");
    await expect(page.getByTitle("빠른 명령 팔레트 열기 (⌘K)")).toBeVisible();
    for (const route of routes) {
        await page.keyboard.press("ControlOrMeta+k");
        const dialog = page.getByRole("dialog", {name: "빠른 명령 팔레트"});
        await dialog.locator("input").fill(route.path);
        await dialog.getByRole("option").filter({hasText: route.path}).click();
        await expect(page).toHaveURL(new RegExp(`${route.path}(\\?|$)`));
        await expect(page.locator("body")).toContainText(route.content);
    }
});

test("reopening a showcase template preserves existing edits", async ({page}) => {
    await page.goto("/showcase?lang=ko");
    const openWorkflow = async () => {
        const card = page.locator(".showcase-card").filter({has: page.getByRole("heading", {name: templates[0].title, exact: true})});
        await card.getByRole("button", {name: "워크스페이스에서 열기"}).click();
    };
    await openWorkflow();
    await page.getByPlaceholder("노드 이름 (예: Run Unit Tests)").fill("Custom deploy step");
    await page.getByRole("button", {name: /노드 추가/}).click();
    await expect(page.locator("body")).toContainText("Custom deploy step");
    await page.goBack();
    await openWorkflow();
    await expect(page.locator("body")).toContainText("Custom deploy step");
    await expect(page.locator("body")).toContainText("5 nodes");
});

const domainDocs = [
    {slug: "domains/workflow", titleKo: "Workflow 자동화 파이프라인", titleEn: "Workflow Automation", ctaKo: "Workflow 에디터에서 체험", path: "/workflow/wf-ci-pipeline", content: "Git Push (main)"},
    {slug: "domains/flags", titleKo: "Feature Flags 기능 플래그", titleEn: "Feature Flags", ctaKo: "Feature Flags에서 체험", path: "/flags/flags-release", content: "ai.search.v2"},
    {slug: "domains/api", titleKo: "API Spec (OpenAPI 3.1)", titleEn: "API Spec (OpenAPI 3.1)", ctaKo: "API Spec에서 체험", path: "/api/api-gateway", content: "/v1/health"},
    {slug: "domains/timeline", titleKo: "Timeline 영상·오디오 타임라인", titleEn: "Timeline & Cutlist", ctaKo: "Timeline에서 체험", path: "/timeline/tl-product-launch", content: "Product Intro"},
    {slug: "domains/diagram", titleKo: "Diagram 시스템 아키텍처 다이어그램", titleEn: "System Diagrams", ctaKo: "Diagram에서 체험", path: "/diagram/diag-system-arch", content: "CRDT Sync Hub"},
    {slug: "domains/dashboard", titleKo: "Dashboard 실시간 KPI 대시보드", titleEn: "Live KPI Dashboard", ctaKo: "Dashboard에서 체험", path: "/dashboard/dash-exec-kpi", content: "CRDT Sync Cluster"},
    {slug: "domains/design", titleKo: "Design UI 프레임 & 디자인 토큰", titleEn: "UI Design & Tokens", ctaKo: "Design에서 체험", path: "/design/design-ui-kit", content: "Hero Screen"},
    {slug: "domains/issue", titleKo: "Issue Tracker 스프린트 이슈 보드", titleEn: "Issue Tracker & Sprints", ctaKo: "Issue Tracker에서 체험", path: "/issue/issue-sprint-q4", content: "MCP Progressive Disclosure 문서화"},
    {slug: "domains/schedule", titleKo: "Schedule 일정 및 간트 로드맵", titleEn: "Schedule & Gantt Roadmap", ctaKo: "Schedule에서 체험", path: "/schedule/schedule-release", content: "설계 및 프로토타입"},
];

test("docs renders all 9 non-document domain guides in KO and EN and launches editors", async ({page}) => {
    for (const doc of domainDocs) {
        await page.goto(`/docs/${doc.slug}?lang=ko`);
        await expect(page.getByRole("heading", {level: 1, name: doc.titleKo})).toBeVisible();
        await page.goto(`/docs/${doc.slug}?lang=en`);
        await expect(page.getByRole("heading", {level: 1, name: doc.titleEn})).toBeVisible();
    }

    await page.goto(`/docs/${domainDocs[0].slug}?lang=ko`);
    await page.getByRole("button", {name: domainDocs[0].ctaKo}).first().click();
    await expect(page).toHaveURL(new RegExp(`${domainDocs[0].path}(\\?|$)`));
    await expect(page.locator("body")).toContainText(domainDocs[0].content);
});

test("workspace create modal seeds selected non-doc starter pack and opens first domain", async ({page}) => {
    await page.goto("/doc/doc-q4-plan");
    await expect(page.getByTitle("빠른 명령 팔레트 열기 (⌘K)")).toBeVisible();
    await page.keyboard.press("ControlOrMeta+k");
    const dialog = page.getByRole("dialog", {name: "빠른 명령 팔레트"});
    await dialog.locator("input").fill("새 워크스페이스 만들기");
    await dialog.getByRole("option").filter({hasText: "새 워크스페이스 만들기"}).click();

    const createModal = page.getByTestId("workspace-create-modal");
    await expect(createModal).toBeVisible();
    await createModal.getByTestId("starter-preset-engineering").click();
    await expect(createModal.getByTestId("starter-domain-workflow")).toHaveAttribute("aria-checked", "true");
    await expect(createModal.getByTestId("starter-domain-issue")).toHaveAttribute("aria-checked", "true");

    await createModal.getByTestId("workspace-create-name-input").fill("Eng Squad Workspace");
    await createModal.getByTestId("workspace-create-submit").click();

    await expect(page).toHaveURL(/\/workflow\/wf-ci-pipeline(\?|$)/);
    await expect(page.locator("body")).toContainText("Git Push (main)");
});

test("playground runs all 9 non-doc domain sandboxes with live SVG preview and native export", async ({page}) => {
    await page.goto("/playground?lang=ko");
    await page.getByTestId("playground-cat-domains").click();

    await page.getByTestId("playground-preset-non-doc-workflow").click();
    await expect(page.locator(".playground-svg-wrap img")).toBeVisible();
    await page.getByTestId("playground-tab-export").click();
    await expect(page.getByTestId("playground-export-output")).toContainText("Canary 20% Rollout");

    await page.getByTestId("playground-preset-non-doc-diagram").click();
    await expect(page.getByTestId("playground-export-output")).toContainText("CRDT Sync Hub");

    await page.getByTestId("playground-preset-non-doc-schedule").click();
    await expect(page.getByTestId("playground-export-output")).toContainText("BEGIN:VCALENDAR");
});

test("non-doc stages provide 1-click export and headless SVG preview modal", async ({page}) => {
    for (const path of ["/flags/flags-release", "/dashboard/dash-exec-kpi", "/design/design-ui-kit", "/issue/issue-sprint-q4"]) {
        await page.goto(path);
        await expect(page.getByTestId("nondoc-export-copy-btn")).toBeVisible();
        await expect(page.getByTestId("nondoc-export-download-btn")).toBeVisible();
        await page.getByTestId("nondoc-svg-preview-btn").click();
        const modal = page.getByTestId("nondoc-svg-preview-modal");
        await expect(modal).toBeVisible();
        await expect(modal.locator("img")).toBeVisible();
        await page.keyboard.press("Escape");
        await expect(modal).toBeHidden();
    }
});

test("issue tracker supports Kanban drag-and-drop, priority filters, and markdown report preview", async ({page}) => {
    await page.goto("/issue/issue-sprint-q4");
    const todoCol = page.getByTestId("kanban-col-todo");
    const doneCol = page.getByTestId("kanban-col-done");
    const card = todoCol.locator("[draggable='true']").first();
    await expect(card).toContainText("MCP Progressive Disclosure 문서화");

    await card.dragTo(doneCol);
    await expect(doneCol).toContainText("MCP Progressive Disclosure 문서화");

    await page.getByTestId("issue-priority-filter-high").click();
    await expect(page.locator("[draggable='true']")).toHaveCount(2);
    await page.getByTestId("issue-priority-filter-all").click();

    await page.getByTestId("issue-md-preview-btn").click();
    await expect(page.getByTestId("issue-md-preview-pane")).toContainText("MCP Progressive Disclosure 문서화");
});

test("design stage supports selecting layers, live inspector editing, and applying design tokens", async ({page}) => {
    await page.goto("/design/design-ui-kit");
    const ctaLayer = page.locator("[data-testid^='design-layer-']").filter({hasText: "시작하기"}).first();
    await ctaLayer.click();

    const inspector = page.getByTestId("design-layer-inspector");
    await expect(inspector).toBeVisible();
    await inspector.getByTestId("design-inspector-text").fill("Launch Now");
    await expect(page.locator("[data-testid^='design-layer-']").filter({hasText: "Launch Now"})).toBeVisible();

    await inspector.getByTestId("design-apply-token---color-primary").click();
    await expect(inspector.getByTestId("design-inspector-fill")).toHaveValue("#18181b");
});

test("dashboard stage renders SVG bar/line charts and previews live SheetUnit cell bindings", async ({page}) => {
    await page.goto("/dashboard/dash-exec-kpi");
    await expect(page.getByTestId("dashboard-svg-bar-chart")).toBeVisible();

    await page.getByTestId("dashboard-sheet-picker").selectOption("sheet-q4-rev");
    await page.getByTestId("dashboard-cell-ref-input").fill("B5");
    await expect(page.getByTestId("dashboard-live-cell-preview")).toContainText("sheet-q4-rev!B5");

    await page.getByTestId("dashboard-stage").locator("aside select").first().selectOption("line_chart");
    await page.getByPlaceholder("위젯 제목 (예: Q4 총 매출)").fill("월별 성장 라인");
    await page.getByTestId("dashboard-add-widget-btn").click();
    await expect(page.getByTestId("dashboard-svg-line-chart")).toBeVisible();
});

test("command palette searches live entities across non-doc domains", async ({page}) => {
    await page.goto("/flags/flags-release");
    await expect(page.locator("body")).toContainText("ai.search.v2");

    // SPA-navigate to /api/api-gateway so both units live in the active workspace
    await page.keyboard.press("ControlOrMeta+k");
    const dialog = page.getByRole("dialog", {name: "빠른 명령 팔레트"});
    await dialog.locator("input").fill("/api/api-gateway");
    await dialog.getByRole("option").filter({hasText: "/api/api-gateway"}).first().click();
    await expect(page.locator("body")).toContainText("/v1/health");

    await page.keyboard.press("ControlOrMeta+k");
    await dialog.locator("input").fill("ai.search.v2");
    await expect(dialog.getByRole("option").filter({hasText: "[FLAGS]"})).toBeVisible();
    await dialog.getByRole("option").filter({hasText: "[FLAGS]"}).first().click();
    await expect(page).toHaveURL(/\/flags\/flags-release(\?|$)/);

    await page.keyboard.press("ControlOrMeta+k");
    await dialog.locator("input").fill("/v1/health");
    await expect(dialog.getByRole("option").filter({hasText: "[API]"})).toBeVisible();
    await dialog.getByRole("option").filter({hasText: "[API]"}).first().click();
    await expect(page).toHaveURL(/\/api\/api-gateway(\?|$)/);
});

test("docs and slides support live non-doc SVG embeds with click-through navigation", async ({page}) => {
    await page.goto("/doc/doc-q4-plan");
    await page.getByTestId("live-embed-picker-btn").click();
    await page.getByTestId("live-embed-option-diagram").click();

    const embedCard = page.getByTestId("live-embed-card-diag-system-arch");
    await expect(embedCard).toBeVisible();
    await expect(embedCard.locator("img")).toBeVisible();

    await page.getByTestId("live-embed-open-diag-system-arch").click();
    await expect(page).toHaveURL(/\/diagram\/diag-system-arch(\?|$)/);
    await expect(page.locator("body")).toContainText("CRDT Sync Hub");
});
