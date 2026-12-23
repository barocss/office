import type {NodeJSON} from "@barocss/doc-sync";
import {extractNodeText} from "@barocss/office-doc";
import type {OfficeUnitKind} from "@barocss/office-schemas";
import {SafeFormulaEvaluator, colIndexToLabel, formatCellValue} from "@barocss/office-sheet";
import type {FormulaEvaluatorOptions, NumberFormatPreset} from "@barocss/office-sheet";
import {extractSlideDeck} from "@barocss/office-slide";
import type {SlideObjectView} from "@barocss/office-slide";
import {DocUnit, SheetUnit} from "@barocss/office-core";
import type {Workspace} from "@barocss/office-core";
import {formatBindingDisplay, getWorkspaceNamedRangesMap} from "./binding.js";
import {lintDocUnit, lintSheetUnit, lintSlideUnit} from "./lint.js";
import type {UnitLintReport} from "./lint.js";
import {renderNonDocUnitSvg} from "./render-non-doc.js";

export interface RenderPreviewOptions {
    /** 0-based slide index for Slides units (defaults to 0). */
    slideIndex?: number;
    /** Overlay Lint bounding boxes & diagnostic badges directly onto the SVG. */
    showLintOverlay?: boolean;
    /** Maximum rows rendered for Sheets preview (defaults to auto-fit up to 20). */
    maxRows?: number;
    /** Maximum columns rendered for Sheets preview (defaults to auto-fit up to 10). */
    maxCols?: number;
    /** Optional formula evaluator options (cross-sheet references, named ranges, custom functions). */
    evaluatorOptions?: FormulaEvaluatorOptions;
}

export interface UnitVisualPreview {
    unitId: string;
    kind: OfficeUnitKind;
    width: number;
    height: number;
    svg: string;
    lint: UnitLintReport;
    metadata: Record<string, unknown>;
}

const FONT_STACK = "-apple-system, BlinkMacSystemFont, 'Apple SD Gothic Neo', 'Noto Sans KR', 'Segoe UI', sans-serif";

function escXml(str: string): string {
    return str
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;")
        .replace(/'/g, "&apos;");
}

function estimateCharWidth(ch: string, fontSize: number): number {
    const code = ch.charCodeAt(0);
    // CJK / Hangul wide glyphs
    if (code >= 0x1100 && code <= 0xd7ff) return fontSize * 0.96;
    if (code >= 0xac00 && code <= 0xd7af) return fontSize * 0.96;
    if (ch === " ") return fontSize * 0.34;
    if (/[A-Z]/.test(ch)) return fontSize * 0.66;
    return fontSize * 0.56;
}

function wrapTextLines(text: string, maxWidthPx: number, fontSize: number, maxLines = 12): string[] {
    const out: string[] = [];
    const safeMax = Math.max(fontSize * 2, maxWidthPx);
    for (const rawLine of text.split("\n")) {
        if (!rawLine) {
            out.push("");
            if (out.length >= maxLines) break;
            continue;
        }
        let line = "";
        let width = 0;
        for (const ch of rawLine) {
            const cw = estimateCharWidth(ch, fontSize);
            if (width + cw > safeMax && line.length > 0) {
                out.push(line);
                if (out.length >= maxLines) break;
                line = ch === " " ? "" : ch;
                width = ch === " " ? 0 : cw;
            } else {
                line += ch;
                width += cw;
            }
        }
        if (out.length < maxLines && (line.length > 0 || rawLine.length === 0)) {
            out.push(line);
        }
        if (out.length >= maxLines) break;
    }
    return out;
}

function renderSlideObjectToSvg(obj: SlideObjectView): string {
    const {x, y, width: w, height: h, rotation = 0} = obj.frame;
    const rawOpacity = typeof obj.opacity === "number" ? obj.opacity : 100;
    const opacity = rawOpacity > 1 ? Math.max(0, Math.min(1, rawOpacity / 100)) : Math.max(0, Math.min(1, rawOpacity));
    const cx = x + w / 2;
    const cy = y + h / 2;
    const transforms: string[] = [];
    if (rotation) transforms.push(`rotate(${rotation} ${cx} ${cy})`);
    const groupAttrs = [
        transforms.length ? `transform="${transforms.join(" ")}"` : "",
        opacity < 1 ? `opacity="${opacity}"` : "",
        obj.shadow ? `filter="url(#drop-shadow)"` : "",
    ]
        .filter(Boolean)
        .join(" ");

    const parts: string[] = [`<g ${groupAttrs}>`];

    if (obj.type === "shape") {
        const fill = obj.fill ?? "#eff6ff";
        const stroke = obj.stroke ?? "#2563eb";
        const sw = obj.strokeWidth ?? 2;
        const dash = obj.dashed ? `stroke-dasharray="8 5"` : "";
        const rx = obj.radius ?? (obj.shapeKind === "rectangle" ? 12 : 0);

        switch (obj.shapeKind) {
            case "ellipse":
                parts.push(
                    `<ellipse cx="${cx}" cy="${cy}" rx="${Math.max(1, w / 2 - sw)}" ry="${Math.max(1, h / 2 - sw)}" fill="${escXml(fill)}" stroke="${escXml(stroke)}" stroke-width="${sw}" ${dash}/>`,
                );
                break;
            case "diamond":
                parts.push(
                    `<polygon points="${cx},${y + sw} ${x + w - sw},${cy} ${cx},${y + h - sw} ${x + sw},${cy}" fill="${escXml(fill)}" stroke="${escXml(stroke)}" stroke-width="${sw}" stroke-linejoin="round" ${dash}/>`,
                );
                break;
            case "triangle":
                parts.push(
                    `<polygon points="${cx},${y + sw} ${x + w - sw},${y + h - sw} ${x + sw},${y + h - sw}" fill="${escXml(fill)}" stroke="${escXml(stroke)}" stroke-width="${sw}" stroke-linejoin="round" ${dash}/>`,
                );
                break;
            case "line":
                parts.push(
                    `<line x1="${x}" y1="${cy}" x2="${x + w}" y2="${cy}" stroke="${escXml(stroke)}" stroke-width="${Math.max(2, sw + 1)}" stroke-linecap="round" ${dash}/>`,
                );
                break;
            case "arrow": {
                const head = Math.min(26, w * 0.25);
                const yMid = cy;
                parts.push(
                    `<line x1="${x}" y1="${yMid}" x2="${Math.max(x, x + w - head)}" y2="${yMid}" stroke="${escXml(stroke)}" stroke-width="${Math.max(3, sw + 1)}" stroke-linecap="round" ${dash}/>`,
                    `<polygon points="${x + w},${yMid} ${x + w - head},${yMid - head * 0.45} ${x + w - head},${yMid + head * 0.45}" fill="${escXml(stroke)}"/>`,
                );
                break;
            }
            default:
                parts.push(
                    `<rect x="${x}" y="${y}" width="${w}" height="${h}" rx="${rx}" fill="${escXml(fill)}" stroke="${escXml(stroke)}" stroke-width="${sw}" ${dash}/>`,
                );
                break;
        }

        const label = obj.label ? formatBindingDisplay(obj.label.trim()) : "";
        if (label) {
            const fs = obj.fontSize ?? 18;
            const lines = wrapTextLines(label, w - 24, fs, 6);
            const lineH = fs * 1.35;
            const startY = cy - ((lines.length - 1) * lineH) / 2 + fs * 0.35;
            const color = obj.textColor || "#0f172a";
            lines.forEach((line, idx) => {
                parts.push(
                    `<text x="${cx}" y="${(startY + idx * lineH).toFixed(1)}" text-anchor="middle" font-family="${FONT_STACK}" font-size="${fs}" font-weight="${idx === 0 ? 700 : 500}" fill="${escXml(color)}">${escXml(line)}</text>`,
                );
            });
        }
    } else if (obj.type === "text-box") {
        const text = formatBindingDisplay(obj.text ?? "");
        const isHero = y < 180 && w > 500;
        const fs = obj.fontSize ?? (isHero ? 36 : 20);
        const weight = isHero ? 700 : 500;
        const align = obj.textAlign ?? "left";
        const anchor = align === "center" ? "middle" : align === "right" ? "end" : "start";
        const tx = align === "center" ? cx : align === "right" ? x + w - 12 : x + 12;
        const color = obj.textColor || "#0f172a";
        const lines = wrapTextLines(text, w - 24, fs, 10);
        const lineH = fs * 1.35;
        lines.forEach((line, idx) => {
            const ty = y + 12 + fs + idx * lineH;
            parts.push(
                `<text x="${tx.toFixed(1)}" y="${ty.toFixed(1)}" text-anchor="${anchor}" font-family="${FONT_STACK}" font-size="${fs}" font-weight="${weight}" fill="${escXml(color)}">${escXml(line)}</text>`,
            );
        });
    } else if (obj.type === "image") {
        const src = obj.src ?? "";
        if (src.startsWith("data:image/")) {
            parts.push(
                `<image x="${x}" y="${y}" width="${w}" height="${h}" href="${escXml(src)}" preserveAspectRatio="xMidYMid slice"/>`,
            );
        } else {
            parts.push(
                `<rect x="${x}" y="${y}" width="${w}" height="${h}" rx="12" fill="#f1f5f9" stroke="#cbd5e1" stroke-width="2" stroke-dasharray="6 4"/>`,
                `<text x="${cx}" y="${cy + 5}" text-anchor="middle" font-family="${FONT_STACK}" font-size="16" fill="#64748b">${escXml(obj.alt || "Image")}</text>`,
            );
        }
    } else if (obj.type === "chart") {
        const accent = obj.accentColor || "#2563eb";
        const kind = obj.chartKind ?? "bar";
        const title = obj.chartTitle ? formatBindingDisplay(obj.chartTitle.trim()) : "";
        const hasLiveSource = Boolean(obj.chartSourceUnitId && obj.chartSourceRange);
        const liveBadge = hasLiveSource ? `⚡ ${obj.chartSourceUnitId}!${obj.chartSourceRange}` : "";
        const data = (obj.chartData ?? []).map(d => ({
            label: formatBindingDisplay(String(d.label ?? "")),
            value: Number.isFinite(Number(d.value)) ? Number(d.value) : 0,
        }));

        parts.push(
            `<rect x="${x}" y="${y}" width="${w}" height="${h}" rx="12" fill="#ffffff" stroke="#e2e8f0" stroke-width="1.5"/>`,
        );

        const hasHeader = Boolean(title || liveBadge);
        if (title) {
            parts.push(
                `<text x="${x + 16}" y="${y + 26}" font-family="${FONT_STACK}" font-size="14" font-weight="700" fill="#0f172a">${escXml(title)}</text>`,
            );
        }
        if (liveBadge) {
            const badgeW = Math.min(w * 0.58, Math.max(96, liveBadge.length * 6.8 + 18));
            const bx = x + w - badgeW - 12;
            const by = y + 10;
            parts.push(
                `<rect x="${bx.toFixed(1)}" y="${by}" width="${badgeW.toFixed(1)}" height="22" rx="11" fill="#eff6ff" stroke="#bfdbfe" stroke-width="1"/>`,
                `<text x="${(bx + badgeW / 2).toFixed(1)}" y="${by + 14.5}" text-anchor="middle" font-family="${FONT_STACK}" font-size="10.5" font-weight="600" fill="#1d4ed8">${escXml(liveBadge)}</text>`,
            );
        }

        const plotX = x + 20;
        const plotY = y + (hasHeader ? 44 : 18);
        const plotW = Math.max(40, w - 40);
        const plotH = Math.max(40, h - (plotY - y) - 32);

        if (data.length === 0) {
            parts.push(
                `<text x="${cx}" y="${(plotY + plotH / 2).toFixed(1)}" text-anchor="middle" font-family="${FONT_STACK}" font-size="13" fill="#94a3b8">No chart data</text>`,
            );
        } else if (kind === "pie") {
            const palette = [accent, "#10b981", "#f59e0b", "#8b5cf6", "#ec4899", "#06b6d4", "#64748b"];
            const values = data.map(d => Math.max(0, d.value));
            const total = values.reduce((a, b) => a + b, 0);
            const pieR = Math.max(18, Math.min(plotW * 0.28, plotH * 0.44));
            const pieCx = plotX + pieR + 12;
            const pieCy = plotY + plotH / 2;

            if (total <= 0) {
                parts.push(
                    `<circle cx="${pieCx.toFixed(1)}" cy="${pieCy.toFixed(1)}" r="${pieR.toFixed(1)}" fill="#e2e8f0"/>`,
                );
            } else {
                const nonZero = values.filter(v => v > 0);
                if (nonZero.length === 1) {
                    const idx = values.findIndex(v => v > 0);
                    parts.push(
                        `<circle cx="${pieCx.toFixed(1)}" cy="${pieCy.toFixed(1)}" r="${pieR.toFixed(1)}" fill="${escXml(palette[idx % palette.length])}" stroke="#ffffff" stroke-width="1.5"/>`,
                    );
                } else {
                    let angle = -Math.PI / 2;
                    values.forEach((v, idx) => {
                        if (v <= 0) return;
                        const sweep = (v / total) * Math.PI * 2;
                        const x1 = pieCx + pieR * Math.cos(angle);
                        const y1 = pieCy + pieR * Math.sin(angle);
                        const nextAngle = angle + sweep;
                        const x2 = pieCx + pieR * Math.cos(nextAngle);
                        const y2 = pieCy + pieR * Math.sin(nextAngle);
                        const largeArc = sweep > Math.PI ? 1 : 0;
                        parts.push(
                            `<path d="M ${pieCx.toFixed(1)} ${pieCy.toFixed(1)} L ${x1.toFixed(1)} ${y1.toFixed(1)} A ${pieR.toFixed(1)} ${pieR.toFixed(1)} 0 ${largeArc} 1 ${x2.toFixed(1)} ${y2.toFixed(1)} Z" fill="${escXml(palette[idx % palette.length])}" stroke="#ffffff" stroke-width="1.5"/>`,
                        );
                        angle = nextAngle;
                    });
                }
            }

            const legendX = pieCx + pieR + 22;
            const maxLegendRows = Math.max(1, Math.min(data.length, Math.floor(plotH / 20)));
            const legendStartY = plotY + Math.max(4, (plotH - maxLegendRows * 20) / 2);
            data.slice(0, maxLegendRows).forEach((d, idx) => {
                const ly = legendStartY + idx * 20;
                const color = palette[idx % palette.length];
                const lbl = `${d.label}: ${d.value}`;
                const clipped = lbl.length > 22 ? `${lbl.slice(0, 21)}…` : lbl;
                parts.push(
                    `<rect x="${legendX.toFixed(1)}" y="${(ly + 2).toFixed(1)}" width="10" height="10" rx="2" fill="${escXml(color)}"/>`,
                    `<text x="${(legendX + 16).toFixed(1)}" y="${(ly + 11).toFixed(1)}" font-family="${FONT_STACK}" font-size="11" fill="#334155">${escXml(clipped)}</text>`,
                );
            });
        } else if (kind === "line") {
            const maxVal = Math.max(1, ...data.map(d => Math.abs(d.value)));
            const baseY = plotY + plotH;
            const midY = plotY + plotH / 2;
            parts.push(
                `<line x1="${plotX}" y1="${midY.toFixed(1)}" x2="${plotX + plotW}" y2="${midY.toFixed(1)}" stroke="#e2e8f0" stroke-width="1" stroke-dasharray="4 3"/>`,
                `<line x1="${plotX}" y1="${baseY.toFixed(1)}" x2="${plotX + plotW}" y2="${baseY.toFixed(1)}" stroke="#cbd5e1" stroke-width="1.2"/>`,
            );
            const pts = data.map((d, idx) => {
                const px =
                    data.length === 1
                        ? plotX + plotW / 2
                        : plotX + 14 + (idx / (data.length - 1)) * Math.max(1, plotW - 28);
                const py = baseY - (Math.max(0, d.value) / maxVal) * Math.max(12, plotH - 18);
                return {px, py, datum: d};
            });
            if (pts.length >= 2) {
                const lineStr = pts.map(p => `${p.px.toFixed(1)},${p.py.toFixed(1)}`).join(" ");
                const areaStr = `${pts[0].px.toFixed(1)},${baseY.toFixed(1)} ${lineStr} ${pts[pts.length - 1].px.toFixed(1)},${baseY.toFixed(1)}`;
                parts.push(
                    `<polygon points="${areaStr}" fill="${escXml(accent)}" opacity="0.12"/>`,
                    `<polyline points="${lineStr}" fill="none" stroke="${escXml(accent)}" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"/>`,
                );
            }
            pts.forEach(({px, py, datum}) => {
                const lbl = datum.label.length > 10 ? `${datum.label.slice(0, 9)}…` : datum.label;
                parts.push(
                    `<circle cx="${px.toFixed(1)}" cy="${py.toFixed(1)}" r="4" fill="#ffffff" stroke="${escXml(accent)}" stroke-width="2.2"/>`,
                    `<text x="${px.toFixed(1)}" y="${(py - 8).toFixed(1)}" text-anchor="middle" font-family="${FONT_STACK}" font-size="10" font-weight="600" fill="#334155">${escXml(String(datum.value))}</text>`,
                    `<text x="${px.toFixed(1)}" y="${(baseY + 16).toFixed(1)}" text-anchor="middle" font-family="${FONT_STACK}" font-size="10.5" fill="#64748b">${escXml(lbl)}</text>`,
                );
            });
        } else {
            // Bar chart (default)
            const maxVal = Math.max(1, ...data.map(d => Math.abs(d.value)));
            const baseY = plotY + plotH;
            const midY = plotY + plotH / 2;
            parts.push(
                `<line x1="${plotX}" y1="${midY.toFixed(1)}" x2="${plotX + plotW}" y2="${midY.toFixed(1)}" stroke="#e2e8f0" stroke-width="1" stroke-dasharray="4 3"/>`,
                `<line x1="${plotX}" y1="${baseY.toFixed(1)}" x2="${plotX + plotW}" y2="${baseY.toFixed(1)}" stroke="#cbd5e1" stroke-width="1.2"/>`,
            );
            const slotW = plotW / data.length;
            const barW = Math.max(8, Math.min(48, slotW * 0.6));
            data.forEach((d, idx) => {
                const barH = Math.max(2, (Math.max(0, d.value) / maxVal) * Math.max(12, plotH - 18));
                const bx = plotX + idx * slotW + (slotW - barW) / 2;
                const by = baseY - barH;
                const bCx = bx + barW / 2;
                const lbl = d.label.length > 10 ? `${d.label.slice(0, 9)}…` : d.label;
                parts.push(
                    `<rect x="${bx.toFixed(1)}" y="${by.toFixed(1)}" width="${barW.toFixed(1)}" height="${barH.toFixed(1)}" rx="4" fill="${escXml(accent)}"/>`,
                    `<text x="${bCx.toFixed(1)}" y="${(by - 6).toFixed(1)}" text-anchor="middle" font-family="${FONT_STACK}" font-size="10" font-weight="600" fill="#334155">${escXml(String(d.value))}</text>`,
                    `<text x="${bCx.toFixed(1)}" y="${(baseY + 16).toFixed(1)}" text-anchor="middle" font-family="${FONT_STACK}" font-size="10.5" fill="#64748b">${escXml(lbl)}</text>`,
                );
            });
        }
    } else if (obj.type === "table") {
        const rows = obj.tableRows && obj.tableRows.length > 0 ? obj.tableRows : [["Column 1", "Column 2"]];
        const rowCount = rows.length;
        const colCount = Math.max(1, ...rows.map(r => r.length));
        const rowH = h / rowCount;
        const colW = w / colCount;
        const hdrFill = obj.headerFill || "#eff6ff";
        const fs = Math.max(10, Math.min(13, rowH * 0.42));

        parts.push(
            `<rect x="${x}" y="${y}" width="${w}" height="${h}" rx="8" fill="#ffffff" stroke="#cbd5e1" stroke-width="1.5"/>`,
        );
        rows.forEach((row, rIdx) => {
            const ry = y + rIdx * rowH;
            const fill = rIdx === 0 ? hdrFill : rIdx % 2 === 1 ? "#ffffff" : "#f8fafc";
            parts.push(
                `<rect x="${x}" y="${ry.toFixed(1)}" width="${w}" height="${rowH.toFixed(1)}" fill="${escXml(fill)}" stroke="#cbd5e1" stroke-width="1"/>`,
            );
            for (let cIdx = 0; cIdx < colCount; cIdx++) {
                const cellX = x + cIdx * colW;
                if (cIdx > 0) {
                    parts.push(
                        `<line x1="${cellX.toFixed(1)}" y1="${ry.toFixed(1)}" x2="${cellX.toFixed(1)}" y2="${(ry + rowH).toFixed(1)}" stroke="#cbd5e1" stroke-width="1"/>`,
                    );
                }
                const cellText = formatBindingDisplay(String(row[cIdx] ?? "").trim());
                const maxChars = Math.max(4, Math.floor((colW - 16) / (fs * 0.65)));
                const clipped = cellText.length > maxChars ? `${cellText.slice(0, maxChars - 1)}…` : cellText;
                parts.push(
                    `<text x="${(cellX + 10).toFixed(1)}" y="${(ry + rowH / 2 + fs * 0.35).toFixed(1)}" font-family="${FONT_STACK}" font-size="${fs.toFixed(1)}" font-weight="${rIdx === 0 ? 700 : 400}" fill="#0f172a">${escXml(clipped)}</text>`,
                );
            }
        });
    }

    parts.push("</g>");
    return parts.join("");
}

/**
 * Headless 1280×720 SVG renderer for DocOffice Slides units.
 * Supports optional Lint overlay highlighting out-of-bounds, overlap, and text overflow frames.
 */
export function renderSlideUnitSvg(unit: DocUnit, options: RenderPreviewOptions = {}): UnitVisualPreview {
    const deck = extractSlideDeck(unit);
    const lint = lintSlideUnit(unit);
    const slideIndex = Math.max(0, Math.min(options.slideIndex ?? 0, Math.max(0, deck.length - 1)));
    const slide = deck[slideIndex];
    const width = slide?.canvas.width ?? 1280;
    const height = slide?.canvas.height ?? 720;
    const bg = slide?.canvas.background ?? "#ffffff";

    const parts: string[] = [
        `<?xml version="1.0" encoding="UTF-8"?>`,
        `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}">`,
        `<defs><filter id="drop-shadow" x="-10%" y="-10%" width="120%" height="125%"><feDropShadow dx="0" dy="6" stdDeviation="8" flood-color="#0f172a" flood-opacity="0.12"/></filter></defs>`,
        `<rect x="0" y="0" width="${width}" height="${height}" fill="${escXml(bg)}"/>`,
    ];

    if (slide) {
        const sorted = [...slide.objects].filter(o => !o.hidden).sort((a, b) => a.frame.z - b.frame.z);
        for (const obj of sorted) {
            parts.push(renderSlideObjectToSvg(obj));
        }

        if (options.showLintOverlay) {
            const slideIssues = lint.issues.filter(i => i.location.startsWith(`slide[${slide.slideNumber}]`));
            for (const iss of slideIssues) {
                const objId = iss.location.split(".")[1];
                const target = sorted.find(o => o.id === objId);
                if (!target) continue;
                const strokeColor = iss.severity === "error" ? "#dc2626" : "#d97706";
                const f = target.frame;
                parts.push(
                    `<rect x="${Math.max(2, f.x)}" y="${Math.max(2, f.y)}" width="${Math.min(width - 4, f.width)}" height="${Math.min(height - 4, f.height)}" fill="none" stroke="${strokeColor}" stroke-width="3" stroke-dasharray="8 4" rx="6"/>`,
                    `<rect x="${Math.max(4, f.x)}" y="${Math.max(4, f.y - 24)}" width="168" height="22" rx="6" fill="${strokeColor}"/>`,
                    `<text x="${Math.max(12, f.x + 8)}" y="${Math.max(19, f.y - 9)}" font-family="${FONT_STACK}" font-size="11" font-weight="700" fill="#ffffff">${escXml(iss.code)}</text>`,
                );
            }
            const statusBg = lint.ok ? "#059669" : "#dc2626";
            const statusText = lint.ok
                ? `Lint OK · Slide ${slide.slideNumber}/${deck.length}`
                : `Lint ${lint.errorCount}E/${lint.warningCount}W · Slide ${slide.slideNumber}/${deck.length}`;
            parts.push(
                `<rect x="${width - 240}" y="${height - 40}" width="224" height="28" rx="14" fill="${statusBg}" opacity="0.92"/>`,
                `<text x="${width - 128}" y="${height - 22}" text-anchor="middle" font-family="${FONT_STACK}" font-size="12" font-weight="700" fill="#ffffff">${escXml(statusText)}</text>`,
            );
        }
    } else {
        parts.push(
            `<text x="${width / 2}" y="${height / 2}" text-anchor="middle" font-family="${FONT_STACK}" font-size="24" fill="#94a3b8">Empty Slide Deck</text>`,
        );
    }

    parts.push("</svg>");

    return {
        unitId: unit.id,
        kind: "slide",
        width,
        height,
        svg: parts.join("\n"),
        lint,
        metadata: {
            slideIndex,
            slideCount: deck.length,
            slideTitle: slide?.title ?? "",
            objectCount: slide?.objects.length ?? 0,
            showLintOverlay: Boolean(options.showLintOverlay),
        },
    };
}

/**
 * Headless SVG table preview renderer for DocOffice Sheets units.
 * Evaluates all formulas via SafeFormulaEvaluator (including cross-sheet references when `evaluatorOptions` is passed),
 * renders styles, data bars, merges, and formula error highlights.
 */
export function renderSheetUnitSvg(unit: SheetUnit, options: RenderPreviewOptions = {}): UnitVisualPreview {
    const lint = lintSheetUnit(unit, Math.max(200, unit.rows), Math.max(52, unit.columns), options.evaluatorOptions);
    const entries = unit.readRange({row: 0, column: 0, rowCount: Math.min(100, unit.rows), columnCount: Math.min(26, unit.columns), limit: 2500});
    const evaluator = new SafeFormulaEvaluator(unit, options.evaluatorOptions);

    let maxPopRow = 0;
    let maxPopCol = 0;
    let formulaCount = 0;
    const cellMap = new Map<string, (typeof entries)[number]>();
    for (const e of entries) {
        cellMap.set(`${e.row}:${e.column}`, e);
        if (e.row > maxPopRow) maxPopRow = e.row;
        if (e.column > maxPopCol) maxPopCol = e.column;
        if (e.cell.formula) formulaCount++;
    }

    const rows = Math.min(options.maxRows ?? 18, Math.max(6, maxPopRow + 2));
    const cols = Math.min(options.maxCols ?? 8, Math.max(4, maxPopCol + 2));

    const pad = 20;
    const rowHeaderW = 46;
    const colHeaderH = 32;
    const colW = 148;
    const rowH = 34;
    const titleBarH = 44;

    const width = pad * 2 + rowHeaderW + cols * colW;
    const height = pad * 2 + titleBarH + colHeaderH + rows * rowH;

    // Precompute numeric max per column for databar conditional formatting
    const colMax = new Map<number, number>();
    for (let r = 0; r < rows; r++) {
        for (let c = 0; c < cols; c++) {
            const val = evaluator.evaluateCell(r, c);
            if (typeof val === "number" && Number.isFinite(val)) {
                colMax.set(c, Math.max(colMax.get(c) ?? 0, Math.abs(val)));
            }
        }
    }

    const parts: string[] = [
        `<?xml version="1.0" encoding="UTF-8"?>`,
        `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}">`,
        `<rect x="0" y="0" width="${width}" height="${height}" fill="#f8fafc"/>`,
        `<rect x="${pad}" y="${pad}" width="${width - pad * 2}" height="${height - pad * 2}" rx="12" fill="#ffffff" stroke="#e2e8f0" stroke-width="1.5"/>`,
        `<text x="${pad + 16}" y="${pad + 27}" font-family="${FONT_STACK}" font-size="14" font-weight="700" fill="#0f172a">Sheet Preview · ${escXml(unit.id)}</text>`,
        `<text x="${width - pad - 16}" y="${pad + 27}" text-anchor="end" font-family="${FONT_STACK}" font-size="12" font-weight="600" fill="${lint.ok ? "#059669" : "#dc2626"}">${lint.ok ? "✓ Lint OK" : `⚠ ${lint.errorCount} Formula Errors`} · ${formulaCount} formulas</text>`,
    ];

    const gx = pad;
    const gy = pad + titleBarH;

    // Header row background
    parts.push(`<rect x="${gx}" y="${gy}" width="${rowHeaderW + cols * colW}" height="${colHeaderH}" fill="#f1f5f9"/>`);
    for (let c = 0; c < cols; c++) {
        const cx = gx + rowHeaderW + c * colW;
        parts.push(
            `<line x1="${cx}" y1="${gy}" x2="${cx}" y2="${gy + colHeaderH + rows * rowH}" stroke="#e2e8f0" stroke-width="1"/>`,
            `<text x="${cx + colW / 2}" y="${gy + 21}" text-anchor="middle" font-family="${FONT_STACK}" font-size="12" font-weight="700" fill="#475569">${colIndexToLabel(c)}</text>`,
        );
    }

    for (let r = 0; r < rows; r++) {
        const ry = gy + colHeaderH + r * rowH;
        parts.push(
            `<rect x="${gx}" y="${ry}" width="${rowHeaderW}" height="${rowH}" fill="#f8fafc"/>`,
            `<line x1="${gx}" y1="${ry}" x2="${gx + rowHeaderW + cols * colW}" y2="${ry}" stroke="#e2e8f0" stroke-width="1"/>`,
            `<text x="${gx + rowHeaderW / 2}" y="${ry + 22}" text-anchor="middle" font-family="${FONT_STACK}" font-size="11" font-weight="600" fill="#64748b">${r + 1}</text>`,
        );

        for (let c = 0; c < cols; c++) {
            const entry = cellMap.get(`${r}:${c}`);
            if (!entry) continue;
            if (typeof entry.cell.mergedBy === "string" && entry.cell.mergedBy) continue;

            const spanC = Math.max(1, Number(entry.cell.mergeCols ?? entry.cell.colSpan ?? 1));
            const spanR = Math.max(1, Number(entry.cell.mergeRows ?? entry.cell.rowSpan ?? 1));
            const cellX = gx + rowHeaderW + c * colW;
            const cellY = ry;
            const cellW = colW * spanC;
            const cellH = rowH * spanR;

            if (typeof entry.cell.fill === "string" && entry.cell.fill) {
                parts.push(
                    `<rect x="${cellX + 0.5}" y="${cellY + 0.5}" width="${cellW - 1}" height="${cellH - 1}" fill="${escXml(entry.cell.fill)}"/>`,
                );
            }

            const evaluated = evaluator.evaluateCell(r, c);
            const isFormulaError = typeof evaluated === "string" && /^#[A-Z0-9/]+[!?]$/.test(evaluated);

            if (entry.cell.condFormat === "databar" && typeof evaluated === "number" && Number.isFinite(evaluated)) {
                const denom = colMax.get(c) || 1;
                const barW = Math.max(4, Math.min(cellW - 8, (Math.abs(evaluated) / denom) * (cellW - 8)));
                parts.push(
                    `<rect x="${cellX + 4}" y="${cellY + 5}" width="${barW.toFixed(1)}" height="${cellH - 10}" rx="4" fill="#bfdbfe" opacity="0.55"/>`,
                );
            }

            const fmt = (entry.cell.numberFormat as NumberFormatPreset | undefined) ?? "general";
            const display = formatCellValue(evaluated, fmt);
            const align =
                (entry.cell.align as string | undefined) ?? (typeof evaluated === "number" ? "right" : "left");
            const anchor = align === "right" ? "end" : align === "center" ? "middle" : "start";
            const textX =
                align === "right" ? cellX + cellW - 10 : align === "center" ? cellX + cellW / 2 : cellX + 10;
            const color = isFormulaError
                ? "#dc2626"
                : typeof entry.cell.textColor === "string" && entry.cell.textColor
                  ? entry.cell.textColor
                  : "#0f172a";
            const truncated = display.length > 22 ? `${display.slice(0, 21)}…` : display;

            parts.push(
                `<text x="${textX.toFixed(1)}" y="${cellY + 22}" text-anchor="${anchor}" font-family="${FONT_STACK}" font-size="12.5" font-weight="${entry.cell.bold || isFormulaError ? 700 : 400}" fill="${escXml(color)}">${escXml(truncated)}</text>`,
            );

            if (isFormulaError && options.showLintOverlay) {
                parts.push(
                    `<rect x="${cellX + 1}" y="${cellY + 1}" width="${cellW - 2}" height="${cellH - 2}" fill="none" stroke="#dc2626" stroke-width="2.5" stroke-dasharray="5 3"/>`,
                );
            }
        }
    }

    parts.push("</svg>");

    return {
        unitId: unit.id,
        kind: "sheet",
        width,
        height,
        svg: parts.join("\n"),
        lint,
        metadata: {
            rows,
            cols,
            populatedCells: entries.length,
            formulaCount,
            showLintOverlay: Boolean(options.showLintOverlay),
        },
    };
}

/**
 * Headless A4-style editorial SVG preview renderer for DocOffice Docs units.
 */
export function renderDocUnitSvg(unit: DocUnit, options: RenderPreviewOptions = {}): UnitVisualPreview {
    const lint = lintDocUnit(unit);
    const model = unit.readModel();
    const children: NodeJSON[] = model.children ?? [];

    const pageW = 794;
    const padX = 64;
    const contentW = pageW - padX * 2;
    let cursorY = 72;

    const elements: string[] = [];
    let headingCount = 0;

    for (const node of children) {
        if (cursorY > 1060) break;
        const text = formatBindingDisplay(extractNodeText(node).trim());

        if (node.type === "heading1" || node.type === "heading2" || node.type === "heading3") {
            headingCount++;
            const fs = node.type === "heading1" ? 26 : node.type === "heading2" ? 19 : 15.5;
            cursorY += node.type === "heading1" ? 6 : 14;
            const lines = wrapTextLines(text || "(빈 제목)", contentW, fs, 3);
            for (const line of lines) {
                elements.push(
                    `<text x="${padX}" y="${cursorY}" font-family="${FONT_STACK}" font-size="${fs}" font-weight="700" fill="#0f172a">${escXml(line)}</text>`,
                );
                cursorY += fs * 1.4;
            }
            if (node.type === "heading1") {
                elements.push(
                    `<line x1="${padX}" y1="${cursorY - 6}" x2="${pageW - padX}" y2="${cursorY - 6}" stroke="#e2e8f0" stroke-width="1"/>`,
                );
                cursorY += 10;
            }
            continue;
        }

        if (node.type === "callout") {
            const tone = String(node.attrs?.tone ?? "info");
            const bg = tone === "warning" ? "#fffbeb" : tone === "success" ? "#ecfdf5" : tone === "ai" ? "#f5f3ff" : "#eff6ff";
            const border = tone === "warning" ? "#f59e0b" : tone === "success" ? "#10b981" : tone === "ai" ? "#7c3aed" : "#3b82f6";
            const lines = wrapTextLines(text, contentW - 36, 13, 4);
            const boxH = Math.max(42, lines.length * 20 + 20);
            elements.push(
                `<rect x="${padX}" y="${cursorY - 6}" width="${contentW}" height="${boxH}" rx="8" fill="${bg}"/>`,
                `<rect x="${padX}" y="${cursorY - 6}" width="4" height="${boxH}" rx="2" fill="${border}"/>`,
            );
            lines.forEach((line, idx) => {
                elements.push(
                    `<text x="${padX + 18}" y="${cursorY + 14 + idx * 20}" font-family="${FONT_STACK}" font-size="13" fill="#1e293b">${escXml(line)}</text>`,
                );
            });
            cursorY += boxH + 10;
            continue;
        }

        if (node.type === "table" && Array.isArray(node.children)) {
            const rows = node.children.slice(0, 8);
            const colCount = Math.max(1, rows[0]?.children?.length ?? 1);
            const colW = contentW / colCount;
            const rowH = 30;
            rows.forEach((row, rIdx) => {
                const ry = cursorY + rIdx * rowH;
                elements.push(
                    `<rect x="${padX}" y="${ry}" width="${contentW}" height="${rowH}" fill="${rIdx === 0 ? "#f1f5f9" : "#ffffff"}" stroke="#cbd5e1" stroke-width="1"/>`,
                );
                (row.children ?? []).slice(0, colCount).forEach((cell, cIdx) => {
                    const cx = padX + cIdx * colW;
                    const cellText = extractNodeText(cell).trim();
                    const clipped = cellText.length > 26 ? `${cellText.slice(0, 25)}…` : cellText;
                    if (cIdx > 0) {
                        elements.push(`<line x1="${cx}" y1="${ry}" x2="${cx}" y2="${ry + rowH}" stroke="#cbd5e1" stroke-width="1"/>`);
                    }
                    elements.push(
                        `<text x="${cx + 10}" y="${ry + 19}" font-family="${FONT_STACK}" font-size="12" font-weight="${rIdx === 0 ? 700 : 400}" fill="#0f172a">${escXml(clipped)}</text>`,
                    );
                });
            });
            cursorY += rows.length * rowH + 18;
            continue;
        }

        if (node.type === "code-block") {
            const lines = wrapTextLines(text, contentW - 28, 12, 6);
            const boxH = Math.max(38, lines.length * 18 + 20);
            elements.push(`<rect x="${padX}" y="${cursorY - 6}" width="${contentW}" height="${boxH}" rx="8" fill="#0f172a"/>`);
            lines.forEach((line, idx) => {
                elements.push(
                    `<text x="${padX + 14}" y="${cursorY + 13 + idx * 18}" font-family="ui-monospace, SFMono-Regular, monospace" font-size="12" fill="#e2e8f0">${escXml(line)}</text>`,
                );
            });
            cursorY += boxH + 12;
            continue;
        }

        if (node.type === "embed") {
            const kind = String(node.attrs?.kind ?? "sheet");
            const targetUnitId = String(node.attrs?.unitId ?? "").trim();
            const targetRange = String(node.attrs?.range ?? "").trim();
            const embedTitle = String(node.attrs?.title ?? "").trim();
            const embedSrc = String(node.attrs?.src ?? "").trim();
            const rangeRef = targetUnitId ? `${targetUnitId}${targetRange ? `!${targetRange}` : ""}` : targetRange;
            const headline =
                kind === "sheet" || (targetUnitId && targetRange)
                    ? `⚡ Live Sheet Embed: ${rangeRef || "sheet"}`
                    : `⚡ Live Embed (${kind}): ${embedTitle || rangeRef || embedSrc || "Embedded Content"}`;
            const showSubtitle = Boolean(embedTitle && embedTitle !== rangeRef);
            const boxH = showSubtitle ? 58 : 44;
            elements.push(
                `<rect x="${padX}" y="${cursorY - 6}" width="${contentW}" height="${boxH}" rx="10" fill="#f8fafc" stroke="#93c5fd" stroke-width="1.5"/>`,
                `<rect x="${padX}" y="${cursorY - 6}" width="5" height="${boxH}" rx="2" fill="#2563eb"/>`,
                `<text x="${padX + 18}" y="${cursorY + 18}" font-family="${FONT_STACK}" font-size="13" font-weight="700" fill="#1e3a8a">${escXml(headline)}</text>`,
            );
            if (showSubtitle) {
                elements.push(
                    `<text x="${padX + 18}" y="${cursorY + 38}" font-family="${FONT_STACK}" font-size="11.5" fill="#475569">${escXml(embedTitle)}</text>`,
                );
            }
            cursorY += boxH + 14;
            continue;
        }

        if (node.type === "columns") {
            const cols = Array.isArray(node.children) ? node.children : [];
            const colCount = Math.max(1, Math.min(3, cols.length || Number(node.attrs?.count ?? 2)));
            const gap = 14;
            const colW = (contentW - gap * (colCount - 1)) / colCount;
            const colLinesList = Array.from({length: colCount}, (_, idx) => {
                const colNode = cols[idx];
                const colText = colNode ? formatBindingDisplay(extractNodeText(colNode).trim()) : "";
                return wrapTextLines(colText || " ", colW - 24, 12.5, 8);
            });
            const maxLines = Math.max(1, ...colLinesList.map(ls => ls.length));
            const boxH = Math.max(48, maxLines * 19 + 24);
            for (let i = 0; i < colCount; i++) {
                const colX = padX + i * (colW + gap);
                elements.push(
                    `<rect x="${colX.toFixed(1)}" y="${cursorY - 6}" width="${colW.toFixed(1)}" height="${boxH}" rx="8" fill="#f8fafc" stroke="#e2e8f0" stroke-width="1.2"/>`,
                );
                const lines = colLinesList[i] ?? [];
                lines.forEach((line, lIdx) => {
                    elements.push(
                        `<text x="${(colX + 12).toFixed(1)}" y="${cursorY + 14 + lIdx * 19}" font-family="${FONT_STACK}" font-size="12.5" fill="#334155">${escXml(line)}</text>`,
                    );
                });
            }
            cursorY += boxH + 14;
            continue;
        }

        // Paragraph / bullet / task / quote
        const prefix =
            node.type === "task"
                ? node.attrs?.checked
                    ? "☑ "
                    : "☐ "
                : node.type === "bullet"
                  ? "• "
                  : node.type === "numbered"
                    ? "1. "
                    : "";
        const lines = wrapTextLines(`${prefix}${text}`, contentW - 12, 13.5, 5);
        for (const line of lines) {
            elements.push(
                `<text x="${padX + (prefix ? 10 : 0)}" y="${cursorY}" font-family="${FONT_STACK}" font-size="13.5" fill="#334155">${escXml(line)}</text>`,
            );
            cursorY += 21;
        }
        cursorY += 6;
    }

    const totalH = Math.max(540, Math.min(1123, cursorY + 48));
    const badgeColor = lint.ok ? "#059669" : "#d97706";
    const badgeText = lint.ok ? "✓ Doc Lint OK" : `⚠ ${lint.issues.length} Lint Issues`;

    const svg = [
        `<?xml version="1.0" encoding="UTF-8"?>`,
        `<svg xmlns="http://www.w3.org/2000/svg" width="${pageW}" height="${totalH}" viewBox="0 0 ${pageW} ${totalH}">`,
        `<rect x="0" y="0" width="${pageW}" height="${totalH}" fill="#ffffff"/>`,
        `<rect x="1" y="1" width="${pageW - 2}" height="${totalH - 2}" fill="none" stroke="#e2e8f0" stroke-width="2"/>`,
        ...elements,
        ...(options.showLintOverlay
            ? [
                  `<rect x="${pageW - 178}" y="18" width="154" height="26" rx="13" fill="${badgeColor}"/>`,
                  `<text x="${pageW - 101}" y="35" text-anchor="middle" font-family="${FONT_STACK}" font-size="11.5" font-weight="700" fill="#ffffff">${escXml(badgeText)}</text>`,
              ]
            : []),
        `</svg>`,
    ].join("\n");

    return {
        unitId: unit.id,
        kind: "doc",
        width: pageW,
        height: totalH,
        svg,
        lint,
        metadata: {
            blockCount: children.length,
            headingCount,
            showLintOverlay: Boolean(options.showLintOverlay),
        },
    };
}

function collectWorkspaceSheetsMap(workspace: Workspace): Record<string, SheetUnit> {
    const sheets: Record<string, SheetUnit> = {};
    for (const m of workspace.listUnits()) {
        if (m.kind === "sheet") {
            const s = workspace.openUnit(m.id);
            if (s instanceof SheetUnit) {
                sheets[m.id] = s;
                if (m.title) sheets[m.title] = s;
            }
        }
    }
    return sheets;
}

/**
 * Unified headless visual preview renderer for all 8 Core Office Apps & domain studios in a Workspace.
 */
export function renderUnitPreview(
    workspace: Workspace,
    unitId: string,
    options: RenderPreviewOptions = {},
): UnitVisualPreview {
    const meta = workspace.getUnitMeta(unitId);
    if (!meta) throw new Error(`Unit not found: ${unitId}`);
    const unit = workspace.openUnit(unitId);
    if (meta.kind === "sheet" && unit instanceof SheetUnit) {
        const sheets = collectWorkspaceSheetsMap(workspace);
        return renderSheetUnitSvg(unit, {
            ...options,
            evaluatorOptions: {
                ...options.evaluatorOptions,
                sheets: {...sheets, ...(options.evaluatorOptions?.sheets ?? {})},
                namedRanges: {...getWorkspaceNamedRangesMap(workspace), ...(options.evaluatorOptions?.namedRanges ?? {})},
            },
        });
    }
    if ((meta.kind === "board" || unitId.startsWith("board-")) && unit instanceof DocUnit) {
        const boardPreview = renderNonDocUnitSvg(workspace, "board", unitId, options);
        if (boardPreview) return boardPreview;
    }
    if (meta.kind === "slide" && unit instanceof DocUnit) {
        return renderSlideUnitSvg(unit, options);
    }
    const nonDocPreview = renderNonDocUnitSvg(workspace, meta.kind, unitId, options);
    if (nonDocPreview) {
        return nonDocPreview;
    }
    if (unit instanceof DocUnit) {
        return renderDocUnitSvg(unit, options);
    }
    throw new Error(`Unsupported unit kind for preview: ${meta.kind}`);
}
