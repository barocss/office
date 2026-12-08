function escapeXml(value: string): string {
    return value
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;")
        .replace(/'/g, "&apos;");
}

function escapeHtmlAttr(value: string): string {
    return escapeXml(value);
}

function extractSvgInnerAndViewBox(rawSvg: string): {viewBox: string; inner: string} {
    const trimmed = rawSvg.trim();
    const openMatch = /<svg\b([^>]*)>([\s\S]*?)<\/svg>/i.exec(trimmed);
    if (!openMatch) {
        return {
            viewBox: "0 0 800 500",
            inner: `<rect width="800" height="500" fill="#ffffff"/><text x="40" y="72" font-family="system-ui, sans-serif" font-size="22" fill="#0f172a">Live Preview</text>`,
        };
    }
    const attrs = openMatch[1] ?? "";
    const inner = openMatch[2] ?? "";
    const vbMatch = /viewBox\s*=\s*["']([^"']+)["']/i.exec(attrs);
    if (vbMatch && vbMatch[1]) {
        return {viewBox: vbMatch[1].trim(), inner};
    }
    const wMatch = /\bwidth\s*=\s*["'](\d+(?:\.\d+)?)/i.exec(attrs);
    const hMatch = /\bheight\s*=\s*["'](\d+(?:\.\d+)?)/i.exec(attrs);
    const w = wMatch ? Number(wMatch[1]) : 800;
    const h = hMatch ? Number(hMatch[1]) : 500;
    return {viewBox: `0 0 ${w} ${h}`, inner};
}

const KIND_BADGE_COLORS: Record<string, {bg: string; fg: string; label: string}> = {
    doc: {bg: "#dbeafe", fg: "#1d4ed8", label: "DOCS"},
    sheet: {bg: "#d1fae5", fg: "#047857", label: "SHEETS"},
    slide: {bg: "#fef3c7", fg: "#b45309", label: "SLIDES"},
    board: {bg: "#ede9fe", fg: "#6d28d9", label: "BOARDS"},
    form: {bg: "#f4f4f5", fg: "#18181b", label: "FORMS"},
    database: {bg: "#e0f2fe", fg: "#0369a1", label: "DATABASE"},
    notebook: {bg: "#ccfbf1", fg: "#0f766e", label: "NOTEBOOK"},
    spec: {bg: "#e4e4e7", fg: "#18181b", label: "SPECS"},
    workflow: {bg: "#e0e7ff", fg: "#4338ca", label: "WORKFLOW"},
    flags: {bg: "#d1fae5", fg: "#047857", label: "FLAGS"},
    api: {bg: "#e0f2fe", fg: "#0369a1", label: "API SPEC"},
    timeline: {bg: "#fce7f3", fg: "#be185d", label: "TIMELINE"},
    diagram: {bg: "#ede9fe", fg: "#6d28d9", label: "DIAGRAM"},
    dashboard: {bg: "#ccfbf1", fg: "#0f766e", label: "DASHBOARD"},
    design: {bg: "#fce7f3", fg: "#be185d", label: "DESIGN"},
    issue: {bg: "#fee2e2", fg: "#b91c1c", label: "ISSUES"},
    schedule: {bg: "#e0f2fe", fg: "#0369a1", label: "SCHEDULE"},
};

/**
 * Generates a 1200x630 branded OpenGraph preview card SVG wrapping a live `renderPreview()` SVG.
 */
export function buildShareOgCardSvg(input: {
    title: string;
    kind: string;
    workspaceName: string;
    previewSvg: string;
    viewCount?: number;
}): string {
    const safeTitle = escapeXml(input.title.trim().slice(0, 64) || "Shared Unit");
    const safeWs = escapeXml(input.workspaceName.trim().slice(0, 40) || "BaroCSS Office");
    const badge = KIND_BADGE_COLORS[input.kind.toLowerCase()] ?? {
        bg: "#e0e7ff",
        fg: "#3730a3",
        label: input.kind.toUpperCase().slice(0, 12) || "UNIT",
    };
    const extracted = extractSvgInnerAndViewBox(input.previewSvg);
    const viewsText =
        typeof input.viewCount === "number" && input.viewCount > 0
            ? `${input.viewCount.toLocaleString("en-US")} views · `
            : "";

    return `<?xml version="1.0" encoding="UTF-8"?>
<svg xmlns="http://www.w3.org/2000/svg" width="1200" height="630" viewBox="0 0 1200 630">
  <defs>
    <linearGradient id="og-bg" x1="0%" y1="0%" x2="100%" y2="100%">
      <stop offset="0%" stop-color="#09090b"/>
      <stop offset="100%" stop-color="#18181b"/>
    </linearGradient>
    <clipPath id="preview-clip">
      <rect x="48" y="138" width="1104" height="444" rx="14"/>
    </clipPath>
  </defs>

  <rect width="1200" height="630" fill="url(#og-bg)"/>

  <!-- Header brand bar -->
  <rect x="48" y="34" width="32" height="32" rx="8" fill="#2563eb"/>
  <text x="64" y="56" text-anchor="middle" font-family="system-ui, -apple-system, sans-serif" font-size="16" font-weight="800" fill="#ffffff">B</text>
  <text x="92" y="56" font-family="system-ui, -apple-system, sans-serif" font-size="17" font-weight="700" fill="#f4f4f5">BaroCSS Office</text>
  <text x="230" y="56" font-family="system-ui, -apple-system, sans-serif" font-size="14" fill="#a1a1aa">· ${safeWs}</text>

  <!-- Domain badge -->
  <rect x="1032" y="34" width="120" height="30" rx="15" fill="${badge.bg}"/>
  <text x="1092" y="54" text-anchor="middle" font-family="system-ui, -apple-system, sans-serif" font-size="12" font-weight="700" fill="${badge.fg}">${escapeXml(badge.label)}</text>

  <!-- Title & subtitle -->
  <text x="48" y="106" font-family="system-ui, -apple-system, sans-serif" font-size="30" font-weight="700" fill="#ffffff">${safeTitle}</text>
  <text x="1152" y="106" text-anchor="end" font-family="system-ui, -apple-system, sans-serif" font-size="13" fill="#a1a1aa">${escapeXml(viewsText)}Live Read-Only Preview</text>

  <!-- Preview stage card -->
  <rect x="48" y="138" width="1104" height="444" rx="14" fill="#ffffff" stroke="#27272a" stroke-width="1.5"/>
  <g clip-path="url(#preview-clip)">
    <svg x="56" y="146" width="1088" height="428" viewBox="${escapeXml(extracted.viewBox)}" preserveAspectRatio="xMidYMin meet">
      ${extracted.inner}
    </svg>
  </g>
</svg>`;
}

export interface ShareOpenGraphMeta {
    title: string;
    description: string;
    shareUrl: string;
    ogImageUrl: string;
}

function buildOgMetaTags(meta: ShareOpenGraphMeta): string {
    const title = escapeHtmlAttr(meta.title);
    const description = escapeHtmlAttr(meta.description);
    const url = escapeHtmlAttr(meta.shareUrl);
    const image = escapeHtmlAttr(meta.ogImageUrl);
    return [
        `<meta property="og:type" content="article" />`,
        `<meta property="og:site_name" content="BaroCSS Office" />`,
        `<meta property="og:title" content="${title}" />`,
        `<meta property="og:description" content="${description}" />`,
        `<meta property="og:url" content="${url}" />`,
        `<meta property="og:image" content="${image}" />`,
        `<meta property="og:image:type" content="image/svg+xml" />`,
        `<meta property="og:image:width" content="1200" />`,
        `<meta property="og:image:height" content="630" />`,
        `<meta name="twitter:card" content="summary_large_image" />`,
        `<meta name="twitter:title" content="${title}" />`,
        `<meta name="twitter:description" content="${description}" />`,
        `<meta name="twitter:image" content="${image}" />`,
    ].join("\n    ");
}

/**
 * Injects dynamic OpenGraph & Twitter Card meta tags into the built SPA `index.html`.
 */
export function injectOpenGraphMeta(indexHtml: string, meta: ShareOpenGraphMeta): string {
    const safeTitle = escapeXml(meta.title);
    const tags = buildOgMetaTags(meta);
    let html = indexHtml;
    if (/<title>[\s\S]*?<\/title>/i.test(html)) {
        html = html.replace(/<title>[\s\S]*?<\/title>/i, `<title>${safeTitle} — BaroCSS Office</title>`);
    }
    if (html.includes("</head>")) {
        return html.replace("</head>", `    ${tags}\n  </head>`);
    }
    return `${tags}\n${html}`;
}

/**
 * Fallback server-rendered HTML document for `/share/:token` when no SPA `staticDir` is mounted.
 */
export function buildStandaloneShareHtml(input: {
    meta: ShareOpenGraphMeta;
    workspaceName: string;
    kind: string;
    previewSvg: string;
}): string {
    const safeTitle = escapeXml(input.meta.title);
    const safeWs = escapeXml(input.workspaceName);
    const safeKind = escapeXml(input.kind.toUpperCase());
    return `<!DOCTYPE html>
<html lang="en">
  <head>
    <meta charset="UTF-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1.0" />
    <title>${safeTitle} — BaroCSS Office</title>
    ${buildOgMetaTags(input.meta)}
    <style>
      body { margin: 0; font-family: system-ui, -apple-system, sans-serif; background: #f4f4f5; color: #09090b; }
      header { display: flex; align-items: center; justify-content: space-between; padding: 12px 24px; background: #ffffff; border-bottom: 1px solid #e4e4e7; }
      main { max-width: 1120px; margin: 24px auto; padding: 0 20px; }
      .frame { background: #ffffff; border: 1px solid #e4e4e7; border-radius: 12px; padding: 16px; box-shadow: 0 4px 20px rgba(0,0,0,0.04); overflow: auto; }
      .frame svg { width: 100%; height: auto; display: block; }
      .badge { display: inline-block; padding: 2px 8px; border-radius: 999px; background: #eff6ff; color: #1d4ed8; font-size: 11px; font-weight: 700; margin-left: 8px; }
    </style>
  </head>
  <body>
    <header>
      <div><strong>${safeTitle}</strong><span class="badge">${safeKind}</span></div>
      <div style="font-size: 13px; color: #52525b;">${safeWs} · BaroCSS Office Read-Only Share</div>
    </header>
    <main>
      <div class="frame">${input.previewSvg}</div>
    </main>
  </body>
</html>`;
}
