import {expect, test} from "@playwright/test";

test("Public site, KO/EN switcher, and interactive Multi-Agent Docs Sandbox work with zero runtime errors", async ({page}) => {
    const pageErrors: string[] = [];
    page.on("pageerror", err => pageErrors.push(err.message));

    await page.goto("/");
    await expect(page.locator("body")).toContainText("BaroCSS Office");

    // Multi-Agent Docs page + interactive 409 Conflict sandbox
    await page.goto("/docs/ai/multi-agent");
    await expect(page.locator("h1")).toContainText("멀티 에이전트 동시 편집");
    await page.getByRole("button", {name: /finance-agent: claim/}).click();
    await page.getByRole("button", {name: /rogue-bot: claim/}).click();
    await expect(page.locator("body")).toContainText("409");

    // Design System & Self-Hosting live docs pages
    await page.goto("/docs/design-system");
    await expect(page.locator("h1")).toContainText("디자인 시스템");
    await page.goto("/docs/self-hosting");
    await expect(page.locator("h1")).toContainText("셀프 호스팅");

    // Changelog & Packages page
    await page.goto("/changelog");
    await expect(page.locator("body")).toContainText("2.1.0");

    expect(pageErrors).toEqual([]);
});

test("All 8 Editors (Docs, Sheets, Slides, Boards, Forms, Database, Notebook, Specs) + Form Submit + Read-Only Share render cleanly", async ({page}) => {
    const pageErrors: string[] = [];
    page.on("pageerror", err => pageErrors.push(err.message));

    // 1. Docs
    await page.goto("/doc/doc-q4-plan");
    await expect(page.locator(".doc-page-sheet, .doc-editor-host, [data-block-index]").first()).toBeVisible();

    // 2. Sheets (Canvas 2D grid + formula bar)
    await page.goto("/sheet/sheet-q4-rev");
    const canvas = page.locator("canvas").first();
    await expect(canvas).toBeVisible();
    const box = await canvas.boundingBox();
    expect((box?.width ?? 0) > 200 && (box?.height ?? 0) > 150).toBeTruthy();

    // 3. Slides
    await page.goto("/slide/slide-exec");
    await expect(page.locator(".slide-notes-bar, .slide-stage-body").first()).toBeVisible();

    // 4. Boards
    await page.goto("/board/board-strategy");
    await expect(page.locator(".board-stage").first()).toBeVisible();

    // 5. Forms Pro: switch to Live Preview, fill & submit response -> saved banner appears
    await page.goto("/form/form-q4-feedback");
    await page.getByRole("tab", {name: /미리보기|Live Preview/}).click();
    const firstInput = page.locator("form.form-live-form input[type='text']").first();
    if (await firstInput.isVisible()) {
        await firstInput.fill("Playwright E2E Tester");
    }
    const selectEl = page.locator("form.form-live-form select").first();
    if (await selectEl.isVisible()) {
        await selectEl.selectOption({index: 1});
    }
    const star5 = page.locator("form.form-live-form .form-star-btn").last();
    if (await star5.isVisible()) {
        await star5.click();
    }
    await page.locator("form.form-live-form button[type='submit']").click();
    await expect(page.locator(".form-submit-banner")).toBeVisible();

    // 6. Database (6th App — Relational Database: Table, Kanban, Timeline, Calendar, Gallery)
    await page.goto("/database/db-roadmap");
    await expect(page.locator("body")).toContainText("제품 로드맵");
    await page.getByRole("tab", {name: /칸반|Kanban/}).click();
    await expect(page.locator("body")).toContainText("진행 중");
    await page.getByRole("tab", {name: /갤러리|Gallery/}).click();
    await expect(page.locator("body")).toContainText("BaroCSS v1.5 Relational Database");
    await page.getByRole("tab", {name: /표|Table/}).click();

    // 7. Notebook (7th App — Executable SQL + JS Data App + Dashboard App Mode)
    await page.goto("/notebook/nb-q4-analysis");
    await expect(page.locator("body")).toContainText("Q4 매출 분석 노트북");
    await page.getByRole("button", {name: /모두 실행|Run All/}).click();
    await expect(page.locator("body")).toContainText("Docs Word Engine");
    await page.goto("/notebook/nb-q4-analysis?mode=app");
    await expect(page.locator("body")).toContainText("Q4 매출 분석 노트북");

    // 8. Specs (8th App — Spec Studio Pro: Project Overview, Clarification Queue, Flow→Board, ?mode=review & Backlinks)
    await page.goto("/spec/spec-q4-search-prd");
    await expect(page.locator("body")).toContainText("PRD");
    await expect(page.locator("body")).toContainText("REQ-001");
    await expect(page.locator("body")).toContainText("%");

    // 8b. Project Overview Dashboard (Constitution + Specs Matrix)
    await page.getByTestId("spec-project-overview-btn").click();
    await expect(page.getByTestId("spec-project-overview")).toBeVisible();
    await expect(page.getByTestId("spec-project-constitution")).toContainText("400ms");

    // 8c. Executive Review & Sign-off Mode (?mode=review)
    await page.goto("/spec/spec-q4-search-prd?mode=review");
    await expect(page.getByTestId("spec-review-view")).toBeVisible();
    await expect(page.getByTestId("spec-review-signoff-panel")).toBeVisible();

    // 8d. Bidirectional Backlinks Pill on Database linked from the Spec
    await page.goto("/database/db-roadmap");
    await expect(page.getByTestId("unit-backlinks-pill")).toBeVisible();
    await page.getByTestId("unit-backlinks-pill").click();
    await expect(page.getByTestId("unit-backlinks-popover")).toContainText("PRD-2026-Q4");

    // 8e. Dark Mode toggle from Topbar overflow menu
    await page.getByTestId("topbar-more-menu").click();
    await page.getByTestId("topbar-theme-toggle").click();
    await expect(page.locator("html")).toHaveAttribute("data-theme", "dark");
    await page.getByTestId("topbar-more-menu").click();
    await page.getByTestId("topbar-theme-toggle").click();
    await expect(page.locator("html")).toHaveAttribute("data-theme", "light");

    // 8f. Public Demo hides multi-workspace switcher by default; ?appMode=full enables 3-Tier Switcher
    await expect(page.getByTestId("workspace-switcher-btn")).toHaveCount(0);

    await page.goto("/database/db-roadmap?appMode=full");
    await page.getByTestId("workspace-switcher-btn").click();
    await expect(page.getByTestId("workspace-switcher-popover")).toBeVisible();
    await page.getByTestId("workspace-switcher-popover").getByText("내 개인 공간").click();
    await expect(page.getByTestId("workspace-switcher-btn")).toContainText("내 개인 공간");

    // 8g. Collapsible Workspace Sidebar & Full-Page Home Dashboard
    await page.getByTestId("sidebar-toggle-btn").click();
    await expect(page.getByTestId("workspace-sidebar")).toBeVisible();
    await page.getByTestId("sidebar-home-btn").click();
    await expect(page.getByTestId("workspace-home-view")).toBeVisible();
    await page.getByTestId("sidebar-toggle-btn").click();

    await page.getByTestId("workspace-switcher-btn").click();
    await page.getByTestId("workspace-switcher-popover").getByText("BaroCSS 전사").click();
    await page.goto("/doc/doc-company-security?ws=ws-company");
    await expect(page.getByTestId("unit-classification-badge")).toContainText("RESTRICTED");

    await page.getByTestId("workspace-switcher-btn").click();
    await page.getByTestId("ws-switcher-settings-btn").click();
    await expect(page.getByTestId("workspace-settings-modal")).toBeVisible();
    await page.keyboard.press("Escape");

    // Restore default public demo route for read-only share check
    await page.goto("/doc/doc-q4-plan?access=view");
    await expect(page.locator("body")).toContainText("읽기 전용 공유 모드");

    expect(pageErrors).toEqual([]);
});
