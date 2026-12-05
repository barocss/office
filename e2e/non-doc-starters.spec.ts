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
