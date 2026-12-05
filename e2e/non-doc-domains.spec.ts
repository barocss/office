import {expect, test} from "@playwright/test";

test("Non-Doc Editors Part 1: Workflow, Feature Flags, and OpenAPI 3.1 Spec render and mutate cleanly", async ({page}) => {
    const pageErrors: string[] = [];
    page.on("pageerror", err => pageErrors.push(err.message));

    // 1. Workflow Stage: add a node and verify execution order updates
    await page.goto("/workflow/wf-e2e-ci");
    await expect(page.locator("body")).toContainText("Execution Order");
    await page.getByPlaceholder("노드 이름 (예: Run Unit Tests)").fill("E2E Deploy Check");
    await page.getByRole("button", {name: /노드 추가/}).click();
    await expect(page.locator("body")).toContainText("E2E Deploy Check");

    // 2. Feature Flags Stage: add a flag and verify it appears in the table
    await page.goto("/flags/flags-e2e-prod");
    await page.getByPlaceholder("flag.key (예: ai.search.v2)").fill("e2e.beta.banner");
    await page.getByPlaceholder("설명").fill("Playwright rollout flag");
    await page.getByRole("button", {name: /플래그 추가/}).click();
    await expect(page.locator("body")).toContainText("e2e.beta.banner");

    // 3. API Spec Stage (OpenAPI 3.1): add an endpoint and verify it appears
    await page.goto("/api/api-e2e-gw");
    await page.getByPlaceholder("/v1/projects/{id}").fill("/v1/e2e-status");
    await page.getByPlaceholder("엔드포인트 요약").fill("E2E Health Endpoint");
    await page.getByRole("button", {name: "추가", exact: true}).click();
    await expect(page.locator("body")).toContainText("/v1/e2e-status");

    expect(pageErrors).toEqual([]);
});

test("Non-Doc Editors Part 2: Timeline, Diagram, and Live Sheet-Bound Dashboard render and mutate cleanly", async ({page}) => {
    const pageErrors: string[] = [];
    page.on("pageerror", err => pageErrors.push(err.message));

    // 4. Timeline Stage: add a clip with subtitle text and verify playhead & clip
    await page.goto("/timeline/tl-e2e-launch");
    await expect(page.locator("body")).toContainText("Playhead:");
    await page.getByPlaceholder("클립 이름 (예: Intro Cut)").fill("E2E Opening Clip");
    await page.getByPlaceholder("자막 텍스트 (선택 · SRT 내보내기 반영)").fill("Playwright Subtitle Line");
    await page.getByRole("button", {name: /클립 추가/}).click();
    await expect(page.locator("body")).toContainText("Playwright Subtitle Line");

    // 5. Diagram Stage: add a component node and verify Mermaid preview updates
    await page.goto("/diagram/diag-e2e-arch");
    await page.getByPlaceholder("컴포넌트 이름 (예: API Gateway)").fill("E2E Edge Cache");
    await page.getByRole("button", {name: /노드 추가/}).click();
    await expect(page.locator("body")).toContainText("E2E Edge Cache");

    // 6. Dashboard Stage: add a KPI widget bound to live Sheet cell (sheet-q4-rev!B5)
    await page.goto("/dashboard/dash-e2e-kpi");
    await page.getByPlaceholder("위젯 제목 (예: Q4 총 매출)").fill("E2E Live Revenue");
    await page.getByPlaceholder("기본 표시 값 (예: ₩145,000,000)").fill("₩0");
    await page.getByPlaceholder("연동 시트 ID (선택, 예: sheet-q4-rev)").fill("sheet-q4-rev");
    await page.getByPlaceholder("연동 셀 (선택, 예: B5)").fill("B5");
    await page.getByRole("button", {name: /위젯 추가/}).click();
    await expect(page.locator("body")).toContainText("E2E Live Revenue");
    await expect(page.locator("body")).toContainText("145,000,000");

    expect(pageErrors).toEqual([]);
});

test("Non-Doc Editors Part 3: Design Canvas, Issue Tracker Kanban, and Schedule render and mutate cleanly", async ({page}) => {
    const pageErrors: string[] = [];
    page.on("pageerror", err => pageErrors.push(err.message));

    // 7. Design Stage: add a frame and a UI layer inside it
    await page.goto("/design/design-e2e-kit");
    await page.getByPlaceholder("예: Mobile Home").fill("E2E Artboard");
    await page.getByRole("button", {name: "프레임 추가"}).click();
    await expect(page.locator("body")).toContainText("E2E Artboard");
    await page.getByPlaceholder("레이어 텍스트 (예: 시작하기)").fill("E2E Primary Button");
    await page.getByRole("button", {name: /레이어 추가/}).click();
    await expect(page.locator("body")).toContainText("E2E Primary Button");

    // 8. Issue Tracker Stage: add an issue card on the 5-column Kanban board
    await page.goto("/issue/issue-e2e-sprint");
    await page.getByPlaceholder("새 이슈 제목 입력 후 Enter...").fill("E2E Verify Kanban Issue");
    await page.getByRole("button", {name: /이슈 추가/}).click();
    await expect(page.locator("body")).toContainText("E2E Verify Kanban Issue");

    // 9. Schedule Stage: add a milestone item and verify it renders on the schedule
    await page.goto("/schedule/schedule-e2e-release");
    await page.getByPlaceholder("일정 제목 (예: v2.2 GA 릴리즈)").fill("E2E GA Milestone");
    await page.getByRole("button", {name: /일정 추가/}).click();
    await expect(page.locator("body")).toContainText("E2E GA Milestone");

    expect(pageErrors).toEqual([]);
});
