import {Workspace} from "@barocss/office-core";
import type {SerializedWorkspaceSnapshot} from "@barocss/office-schemas";
import {createOffice, importWorkspaceSnapshot} from "@barocss/office-sdk";
import type {RenderPreviewOptions, UnitVisualPreview} from "@barocss/office-sdk";

export interface ViewerHtmlOptions {
    /** Document title shown in the browser tab and top header. */
    title?: string;
    /** Unit ID to display initially (defaults to the first unit in the workspace). */
    initialUnitId?: string;
    /** 0-based slide index when previewing a slide deck. */
    slideIndex?: number;
    /** Draw lint bounding-box overlays onto the rendered SVG. */
    showLintOverlay?: boolean;
    /** Color theme: "light" (default) or "dark". */
    theme?: "light" | "dark";
    /** Optional base URL for interactive unit switching via query params (used by viewer server). */
    liveServerMode?: boolean;
}

function escapeHtml(text: string): string {
    return text
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;")
        .replace(/'/g, "&#39;");
}

function renderUnitPreviewSafe(
    workspace: Workspace,
    unitId: string,
    options: RenderPreviewOptions,
): UnitVisualPreview | null {
    try {
        return createOffice(workspace).renderPreview(unitId, options);
    } catch {
        return null;
    }
}

/**
 * Renders a single unit preview into a self-contained HTML document.
 */
export function renderUnitViewerHtml(
    workspace: Workspace,
    unitId: string,
    options: ViewerHtmlOptions = {},
): string {
    return renderWorkspaceViewerHtml(workspace, {...options, initialUnitId: unitId});
}

/**
 * Renders a zero-framework, self-contained HTML viewer for all units in a Workspace.
 * Works both as a static `.html` export and as the page served by `startOfficeViewerServer`.
 */
export function renderWorkspaceViewerHtml(
    workspace: Workspace,
    options: ViewerHtmlOptions = {},
): string {
    const units = workspace.listUnits();
    const activeUnit =
        (options.initialUnitId ? units.find(u => u.id === options.initialUnitId) : undefined) ??
        units[0] ??
        null;
    const slideIndex = Math.max(0, options.slideIndex ?? 0);
    const showLintOverlay = Boolean(options.showLintOverlay);
    const theme = options.theme === "dark" ? "dark" : "light";
    const pageTitle = options.title ?? (activeUnit ? `${activeUnit.title} — BaroCSS Office Viewer` : "BaroCSS Office Viewer");

    const preview = activeUnit
        ? renderUnitPreviewSafe(workspace, activeUnit.id, {slideIndex, showLintOverlay})
        : null;

    const lintOk = preview ? preview.lint.ok : true;
    const lintSummary = preview
        ? preview.lint.ok
            ? "Lint OK"
            : `Errors: ${preview.lint.errorCount} · Warnings: ${preview.lint.warningCount}`
        : "No Preview";

    const slideCount =
        preview && typeof preview.metadata?.slideCount === "number" ? preview.metadata.slideCount : 1;

    const sidebarHtml =
        units.length === 0
            ? `<div class="ov-empty-list">No units in workspace</div>`
            : units
                  .map(u => {
                      const isActive = activeUnit?.id === u.id;
                      const href = options.liveServerMode
                          ? `/?unit=${encodeURIComponent(u.id)}${showLintOverlay ? "&lint=1" : ""}`
                          : `#${encodeURIComponent(u.id)}`;
                      return `<a class="ov-unit-item${isActive ? " active" : ""}" href="${href}" data-unit-id="${escapeHtml(u.id)}">
  <span class="ov-unit-kind">${escapeHtml(u.kind)}</span>
  <span class="ov-unit-title">${escapeHtml(u.title || u.id)}</span>
</a>`;
                  })
                  .join("\n");

    const slideNavHtml =
        activeUnit && activeUnit.kind === "slide" && slideCount > 1 && options.liveServerMode
            ? `<div class="ov-slide-nav">
  <a class="ov-btn${slideIndex <= 0 ? " disabled" : ""}" href="/?unit=${encodeURIComponent(activeUnit.id)}&slide=${Math.max(0, slideIndex - 1)}${showLintOverlay ? "&lint=1" : ""}">Prev</a>
  <span class="ov-slide-counter">Slide ${slideIndex + 1} / ${slideCount}</span>
  <a class="ov-btn${slideIndex >= slideCount - 1 ? " disabled" : ""}" href="/?unit=${encodeURIComponent(activeUnit.id)}&slide=${Math.min(slideCount - 1, slideIndex + 1)}${showLintOverlay ? "&lint=1" : ""}">Next</a>
</div>`
            : "";

    const stageContent = preview
        ? `<div class="ov-svg-frame" data-unit-id="${escapeHtml(preview.unitId)}" data-unit-kind="${escapeHtml(preview.kind)}">${preview.svg}</div>`
        : `<div class="ov-empty-stage">Select a unit to preview or add content via <code>@barocss/office-sdk</code>.</div>`;

    return `<!doctype html>
<html lang="en" data-theme="${theme}">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>${escapeHtml(pageTitle)}</title>
  <style>
    :root {
      --ov-bg: #f8fafc;
      --ov-surface: #ffffff;
      --ov-border: #e2e8f0;
      --ov-text: #0f172a;
      --ov-muted: #64748b;
      --ov-accent: #18181b;
      --ov-ok-bg: #ecfdf5;
      --ov-ok-fg: #047857;
      --ov-err-bg: #fef2f2;
      --ov-err-fg: #b91c1c;
    }
    html[data-theme="dark"] {
      --ov-bg: #09090b;
      --ov-surface: #18181b;
      --ov-border: #27272a;
      --ov-text: #f4f4f5;
      --ov-muted: #a1a1aa;
      --ov-accent: #f4f4f5;
      --ov-ok-bg: #064e3b;
      --ov-ok-fg: #6ee7b7;
      --ov-err-bg: #7f1d1d;
      --ov-err-fg: #fca5a5;
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
      background: var(--ov-bg);
      color: var(--ov-text);
      display: flex;
      flex-direction: column;
      min-height: 100vh;
    }
    .ov-header {
      height: 48px;
      padding: 0 16px;
      border-bottom: 1px solid var(--ov-border);
      background: var(--ov-surface);
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
    }
    .ov-brand { display: flex; align-items: center; gap: 10px; font-size: 13px; font-weight: 600; }
    .ov-badge {
      font-size: 11px;
      font-weight: 600;
      padding: 2px 8px;
      border-radius: 999px;
      background: var(--ov-ok-bg);
      color: var(--ov-ok-fg);
    }
    .ov-badge.err { background: var(--ov-err-bg); color: var(--ov-err-fg); }
    .ov-actions { display: flex; align-items: center; gap: 8px; }
    .ov-btn {
      font-size: 12px;
      padding: 4px 10px;
      border-radius: 6px;
      border: 1px solid var(--ov-border);
      background: var(--ov-surface);
      color: var(--ov-text);
      text-decoration: none;
      cursor: pointer;
    }
    .ov-btn.disabled { opacity: 0.45; pointer-events: none; }
    .ov-body { flex: 1; display: flex; min-height: 0; }
    .ov-sidebar {
      width: 240px;
      border-right: 1px solid var(--ov-border);
      background: var(--ov-surface);
      padding: 12px 8px;
      display: flex;
      flex-direction: column;
      gap: 4px;
      overflow-y: auto;
    }
    .ov-unit-item {
      display: flex;
      align-items: center;
      gap: 8px;
      padding: 7px 10px;
      border-radius: 6px;
      text-decoration: none;
      color: var(--ov-text);
      font-size: 12.5px;
    }
    .ov-unit-item.active { background: var(--ov-bg); font-weight: 600; border: 1px solid var(--ov-border); }
    .ov-unit-kind {
      font-size: 10px;
      text-transform: uppercase;
      padding: 1px 5px;
      border-radius: 4px;
      border: 1px solid var(--ov-border);
      color: var(--ov-muted);
      font-family: ui-monospace, SFMono-Regular, Menlo, monospace;
    }
    .ov-unit-title { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
    .ov-main {
      flex: 1;
      padding: 24px;
      overflow: auto;
      display: flex;
      flex-direction: column;
      align-items: center;
      gap: 16px;
    }
    .ov-svg-frame {
      background: #ffffff;
      border: 1px solid var(--ov-border);
      border-radius: 10px;
      padding: 12px;
      box-shadow: 0 4px 20px rgba(0, 0, 0, 0.06);
      max-width: 100%;
      overflow: auto;
    }
    .ov-svg-frame svg { display: block; max-width: 100%; height: auto; }
    .ov-slide-nav { display: flex; align-items: center; gap: 10px; font-size: 12px; color: var(--ov-muted); }
    .ov-empty-list, .ov-empty-stage { color: var(--ov-muted); font-size: 13px; padding: 16px; }
    @media print {
      .ov-header, .ov-sidebar, .ov-slide-nav { display: none !important; }
      .ov-main { padding: 0; }
      .ov-svg-frame { border: none; box-shadow: none; padding: 0; }
    }
  </style>
</head>
<body>
  <header class="ov-header">
    <div class="ov-brand">
      <span>BaroCSS Office Viewer</span>
      ${activeUnit ? `<span class="ov-unit-kind">${escapeHtml(activeUnit.kind)}</span><span>${escapeHtml(activeUnit.title || activeUnit.id)}</span>` : ""}
      <span class="ov-badge${lintOk ? "" : " err"}">${escapeHtml(lintSummary)}</span>
    </div>
    <div class="ov-actions">
      <button type="button" class="ov-btn" onclick="document.documentElement.dataset.theme = document.documentElement.dataset.theme === 'dark' ? 'light' : 'dark'">Theme</button>
      <button type="button" class="ov-btn" onclick="window.print()">Print</button>
    </div>
  </header>
  <div class="ov-body">
    <aside class="ov-sidebar">${sidebarHtml}</aside>
    <main class="ov-main">
      ${slideNavHtml}
      ${stageContent}
    </main>
  </div>
</body>
</html>`;
}

/**
 * Convenience helper to render a serialized workspace snapshot directly into viewer HTML.
 */
export function renderSnapshotViewerHtml(
    snapshot: SerializedWorkspaceSnapshot,
    options: ViewerHtmlOptions = {},
): string {
    const ws = new Workspace({actor: "office-viewer"});
    try {
        importWorkspaceSnapshot(ws, snapshot, {replace: true});
        return renderWorkspaceViewerHtml(ws, options);
    } finally {
        ws.dispose({discardHistory: true});
    }
}
