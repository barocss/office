import {DocUnit} from "@barocss/office-core";
import type {Workspace} from "@barocss/office-core";
import {extractSlideDeck} from "@barocss/office-slide";
import {WorkflowFacade} from "./workflow.js";
import {FlagsFacade} from "./flags.js";
import {ApiSpecFacade} from "./api-spec.js";
import {TimelineFacade} from "./timeline.js";
import {DiagramFacade} from "./diagram.js";
import {DashboardFacade} from "./dashboard.js";
import {DesignFacade} from "./design.js";
import {IssueTrackerFacade} from "./issue.js";
import {ScheduleFacade} from "./schedule.js";
import {DatabaseFacade} from "./database.js";
import {NotebookFacade} from "./notebook.js";
import {FormFacade} from "./form.js";
import {SpecFacade} from "./spec.js";
import {
    lintDatabaseUnit,
    lintFormUnit,
    lintNotebookUnit,
    lintSlideUnit,
    lintSpecUnit,
} from "./lint.js";
import type {RenderPreviewOptions, UnitVisualPreview} from "./render.js";
import type {UnitLintReport} from "./lint.js";

const FONT_STACK = "-apple-system, BlinkMacSystemFont, 'Apple SD Gothic Neo', 'Noto Sans KR', 'Segoe UI', sans-serif";
const MONO_STACK = "ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, monospace";

function escXml(str: string): string {
    return str
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;")
        .replace(/'/g, "&apos;");
}

function clip(str: string, max: number): string {
    return str.length > max ? `${str.slice(0, Math.max(1, max - 1))}…` : str;
}

function frameSvg(
    width: number,
    height: number,
    title: string,
    subtitle: string,
    lint: UnitLintReport,
    bodyParts: string[],
    showLintOverlay?: boolean,
): string {
    const lintColor = lint.ok ? "#059669" : "#dc2626";
    const lintText = lint.ok
        ? "✓ Lint OK"
        : `⚠ ${lint.errorCount}E / ${lint.warningCount}W`;
    return [
        `<?xml version="1.0" encoding="UTF-8"?>`,
        `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}">`,
        `<rect x="0" y="0" width="${width}" height="${height}" fill="#f8fafc"/>`,
        `<rect x="16" y="16" width="${width - 32}" height="${height - 32}" rx="12" fill="#ffffff" stroke="#e2e8f0" stroke-width="1.5"/>`,
        `<text x="36" y="46" font-family="${FONT_STACK}" font-size="16" font-weight="700" fill="#0f172a">${escXml(clip(title, 56))}</text>`,
        `<text x="36" y="66" font-family="${FONT_STACK}" font-size="12" fill="#64748b">${escXml(clip(subtitle, 78))}</text>`,
        `<line x1="16" y1="80" x2="${width - 16}" y2="80" stroke="#e2e8f0" stroke-width="1"/>`,
        ...bodyParts,
        ...(showLintOverlay !== false
            ? [
                  `<rect x="${width - 168}" y="28" width="132" height="26" rx="13" fill="${lintColor}"/>`,
                  `<text x="${width - 102}" y="45" text-anchor="middle" font-family="${FONT_STACK}" font-size="11.5" font-weight="700" fill="#ffffff">${escXml(lintText)}</text>`,
              ]
            : []),
        `</svg>`,
    ].join("\n");
}

export function renderNonDocUnitSvg(
    workspace: Workspace,
    kind: string,
    unitId: string,
    options: RenderPreviewOptions = {},
): UnitVisualPreview | null {
    if (kind === "board") {
        const unit = workspace.openUnit(unitId);
        if (!(unit instanceof DocUnit)) return null;
        const lint = lintSlideUnit(unit);
        const deck = extractSlideDeck(unit);
        const slide = deck[0];
        const objects = slide ? slide.objects.filter(o => !o.hidden) : [];
        const frames = objects.filter(o => o.type === "shape" && o.shapeKind === "frame");
        const freehands = objects.filter(o => o.type === "shape" && o.shapeKind === "freehand");
        const connectors = objects.filter(o => o.type === "shape" && (o.shapeKind === "arrow" || o.shapeKind === "line"));
        const cards = objects.filter(
            o =>
                !(o.type === "shape" && (o.shapeKind === "arrow" || o.shapeKind === "line" || o.shapeKind === "frame" || o.shapeKind === "freehand")),
        );
        const allBounds = [...frames, ...cards, ...freehands];
        let minX = 0;
        let minY = 0;
        let maxX = 880;
        let maxY = 420;
        if (allBounds.length > 0) {
            minX = Math.min(...allBounds.map(c => c.frame.x)) - 44;
            minY = Math.min(...allBounds.map(c => c.frame.y)) - 44;
            maxX = Math.max(...allBounds.map(c => c.frame.x + c.frame.width)) + 44;
            maxY = Math.max(...allBounds.map(c => c.frame.y + c.frame.height)) + 44;
        }
        const width = Math.max(920, Math.round(maxX - minX) + 72);
        const height = Math.max(460, Math.round(maxY - minY) + 120);
        const offsetX = 36 - minX;
        const offsetY = 96 - minY;
        const cardById = new Map(cards.map(c => [c.id, c]));

        const parts: string[] = [
            `<defs><marker id="bd-arr" markerWidth="10" markerHeight="10" refX="8" refY="5" orient="auto"><path d="M 1 1 L 9 5 L 1 9 z" fill="#4f46e5"/></marker></defs>`,
        ];
        for (const fr of frames) {
            const fx = fr.frame.x + offsetX;
            const fy = fr.frame.y + offsetY;
            parts.push(
                `<rect x="${fx}" y="${fy}" width="${fr.frame.width}" height="${fr.frame.height}" rx="14" fill="${escXml(fr.fill || "#f4f4f5")}" fill-opacity="0.65" stroke="${escXml(fr.stroke || "#a1a1aa")}" stroke-width="1.5" stroke-dasharray="6 4"/>`,
                `<text x="${fx + 14}" y="${fy + 22}" font-family="${FONT_STACK}" font-size="12" font-weight="700" fill="#52525b">${escXml(fr.label || "섹션")}</text>`,
            );
        }
        for (const conn of connectors) {
            const src = conn.fromId ? cardById.get(conn.fromId) : undefined;
            const dst = conn.toId ? cardById.get(conn.toId) : undefined;
            if (!src || !dst) continue;
            const x1 = src.frame.x + src.frame.width + offsetX;
            const y1 = src.frame.y + src.frame.height / 2 + offsetY;
            const x2 = dst.frame.x + offsetX;
            const y2 = dst.frame.y + dst.frame.height / 2 + offsetY;
            const mx = (x1 + x2) / 2;
            const dash = conn.dashed ? `stroke-dasharray="7 5"` : "";
            parts.push(
                `<path d="M ${x1.toFixed(1)} ${y1.toFixed(1)} C ${mx.toFixed(1)} ${y1.toFixed(1)}, ${mx.toFixed(1)} ${y2.toFixed(1)}, ${x2.toFixed(1)} ${y2.toFixed(1)}" fill="none" stroke="${escXml(conn.stroke || "#4f46e5")}" stroke-width="2" ${dash} marker-end="url(#bd-arr)"/>`,
            );
            if (conn.label) {
                parts.push(
                    `<text x="${mx.toFixed(1)}" y="${((y1 + y2) / 2 - 6).toFixed(1)}" text-anchor="middle" font-family="${FONT_STACK}" font-size="11" font-weight="600" fill="#334155">${escXml(conn.label)}</text>`,
                );
            }
        }
        for (const c of cards) {
            const cx = c.frame.x + offsetX;
            const cy = c.frame.y + offsetY;
            const label = (c.type === "text-box" ? c.text : c.label) ?? "";
            const rx = (c.radius ?? 12) >= 20 ? 22 : 10;
            parts.push(
                `<rect x="${cx}" y="${cy}" width="${c.frame.width}" height="${c.frame.height}" rx="${rx}" fill="${escXml(c.fill || "#fef08a")}" stroke="${escXml(c.stroke || "#cbd5e1")}" stroke-width="1.8"/>`,
                `<text x="${(cx + c.frame.width / 2).toFixed(1)}" y="${(cy + c.frame.height / 2 + 5).toFixed(1)}" text-anchor="middle" font-family="${FONT_STACK}" font-size="13" font-weight="600" fill="#0f172a">${escXml(clip(label.replace(/\n+/g, " · "), 32))}</text>`,
            );
        }
        for (const fh of freehands) {
            if (!fh.points) continue;
            const ox = fh.frame.x + offsetX;
            const oy = fh.frame.y + offsetY;
            const pts = fh.points
                .split(/\s+/)
                .map(pair => {
                    const [px, py] = pair.split(",").map(Number);
                    return Number.isFinite(px) && Number.isFinite(py) ? `${Math.round(ox + px)},${Math.round(oy + py)}` : "";
                })
                .filter(Boolean)
                .join(" ");
            if (pts) {
                parts.push(
                    `<polyline points="${pts}" fill="none" stroke="${escXml(fh.stroke || "#18181b")}" stroke-width="${fh.strokeWidth ?? 2.5}" stroke-linecap="round"/>`,
                );
            }
        }
        const title = workspace.getUnitMeta(unitId)?.title || unitId;
        return {
            unitId,
            kind: workspace.getUnitMeta(unitId)?.kind ?? "board",
            width,
            height,
            svg: frameSvg(
                width,
                height,
                title,
                `Infinite Board & Mindmap · ${cards.length} nodes · ${connectors.length} connectors · ${frames.length} frames`,
                lint,
                parts,
                options.showLintOverlay,
            ),
            lint,
            metadata: {cardCount: cards.length, connectorCount: connectors.length, frameCount: frames.length},
        };
    }

    if (kind === "database") {
        const unit = workspace.openUnit(unitId);
        if (!(unit instanceof DocUnit)) return null;
        const db = new DatabaseFacade(workspace, unit);
        const spec = db.getSpec();
        const lint = lintDatabaseUnit(workspace, unit);
        const cols = spec.columns.slice(0, 10);
        const recs = spec.records.slice(0, 12);
        const colW = 156;
        const width = Math.max(920, 72 + Math.max(1, cols.length) * colW);
        const rowH = 34;
        const parts: string[] = [];

        // Views pills row
        let vx = 36;
        for (const v of spec.views.slice(0, 6)) {
            const pillText = `${v.type.toUpperCase()} · ${v.name}`;
            const pw = Math.max(88, pillText.length * 7.4 + 20);
            parts.push(
                `<rect x="${vx}" y="92" width="${pw.toFixed(1)}" height="24" rx="12" fill="#eff6ff" stroke="#bfdbfe"/>`,
                `<text x="${(vx + pw / 2).toFixed(1)}" y="108" text-anchor="middle" font-family="${FONT_STACK}" font-size="11" font-weight="600" fill="#1d4ed8">${escXml(clip(pillText, 24))}</text>`,
            );
            vx += pw + 8;
        }

        const tableY = 128;
        const tableW = Math.max(1, cols.length) * colW;
        parts.push(`<rect x="36" y="${tableY}" width="${tableW}" height="${rowH}" rx="6" fill="#f1f5f9" stroke="#cbd5e1"/>`);
        cols.forEach((col, cIdx) => {
            const cx = 36 + cIdx * colW;
            if (cIdx > 0) {
                parts.push(`<line x1="${cx}" y1="${tableY}" x2="${cx}" y2="${tableY + rowH * (recs.length + 1)}" stroke="#e2e8f0"/>`);
            }
            parts.push(
                `<text x="${cx + 10}" y="${tableY + 15}" font-family="${MONO_STACK}" font-size="9.5" font-weight="700" fill="#64748b">${escXml(col.type.toUpperCase())}</text>`,
                `<text x="${cx + 10}" y="${tableY + 29}" font-family="${FONT_STACK}" font-size="12" font-weight="700" fill="#0f172a">${escXml(clip(col.name, 18))}</text>`,
            );
        });

        recs.forEach((rec, rIdx) => {
            const ry = tableY + (rIdx + 1) * rowH;
            parts.push(
                `<rect x="36" y="${ry}" width="${tableW}" height="${rowH}" fill="${rIdx % 2 === 0 ? "#ffffff" : "#f8fafc"}" stroke="#e2e8f0"/>`,
            );
            cols.forEach((col, cIdx) => {
                const cx = 36 + cIdx * colW;
                const rawVal = col.type === "rollup" ? db.resolveRollupValue(rec, col) : rec.values[col.id];
                const textVal =
                    Array.isArray(rawVal)
                        ? rawVal.join(", ")
                        : typeof rawVal === "boolean"
                          ? rawVal
                              ? "☑ true"
                              : "☐ false"
                          : rawVal === null || rawVal === undefined
                            ? ""
                            : String(rawVal);
                parts.push(
                    `<text x="${cx + 10}" y="${ry + 21}" font-family="${FONT_STACK}" font-size="12" fill="#334155">${escXml(clip(textVal, 19))}</text>`,
                );
            });
        });

        const height = Math.max(360, tableY + (recs.length + 1) * rowH + 44);
        return {
            unitId,
            kind: "database",
            width,
            height,
            svg: frameSvg(
                width,
                height,
                `${spec.icon ? `${spec.icon} ` : ""}${spec.title}`,
                `Relational Database · ${spec.columns.length} columns · ${spec.records.length} records · ${spec.views.length} views`,
                lint,
                parts,
                options.showLintOverlay,
            ),
            lint,
            metadata: {
                columnCount: spec.columns.length,
                recordCount: spec.records.length,
                viewCount: spec.views.length,
            },
        };
    }

    if (kind === "notebook") {
        const unit = workspace.openUnit(unitId);
        if (!(unit instanceof DocUnit)) return null;
        const nb = new NotebookFacade(workspace, unit);
        const spec = nb.getSpec();
        const lint = lintNotebookUnit(workspace, unit);
        const width = 960;
        const parts: string[] = [];
        let cursorY = 96;

        if (spec.params && spec.params.length > 0) {
            const paramSummary = spec.params.map(p => `${p.name}=${p.value}`).join(" · ");
            parts.push(
                `<rect x="36" y="${cursorY}" width="${width - 72}" height="30" rx="8" fill="#f5f3ff" stroke="#ddd6fe"/>`,
                `<text x="50" y="${cursorY + 20}" font-family="${MONO_STACK}" font-size="11.5" font-weight="600" fill="#5b21b6">Params: ${escXml(clip(paramSummary, 96))}</text>`,
            );
            cursorY += 42;
        }

        const typeColors: Record<string, {bg: string; fg: string}> = {
            sql: {bg: "#dbeafe", fg: "#1d4ed8"},
            js: {bg: "#fef3c7", fg: "#b45309"},
            markdown: {bg: "#f1f5f9", fg: "#334155"},
        };

        for (const cell of spec.cells.slice(0, 8)) {
            const tc = typeColors[cell.type] ?? typeColors.sql;
            const srcPreview = cell.source.replace(/\s+/g, " ").trim();
            let outLine = `output: ${cell.outputKind}`;
            if (cell.outputJson) {
                try {
                    const parsed = JSON.parse(cell.outputJson) as Record<string, unknown>;
                    if (cell.outputKind === "scalar") {
                        outLine = `→ ${String(parsed.value ?? cell.outputJson)}`;
                    } else if (cell.outputKind === "table" && Array.isArray(parsed.rows)) {
                        const cols = Array.isArray(parsed.columns) ? parsed.columns.join(", ") : "";
                        outLine = `→ Table (${parsed.rows.length} rows · [${cols}])`;
                    } else if (cell.outputKind === "chart") {
                        outLine = `→ Chart (${String(parsed.kind ?? "bar")} · ${String(parsed.title ?? "")})`;
                    } else if (cell.outputKind === "error") {
                        outLine = `⚠ ${String(parsed.error ?? parsed.message ?? cell.outputJson)}`;
                    }
                } catch {
                    outLine = `→ ${cell.outputJson}`;
                }
            }
            const cardH = 68;
            parts.push(
                `<rect x="36" y="${cursorY}" width="${width - 72}" height="${cardH}" rx="9" fill="#fafafa" stroke="${cell.outputKind === "error" ? "#fca5a5" : "#e2e8f0"}"/>`,
                `<rect x="48" y="${cursorY + 10}" width="58" height="20" rx="5" fill="${tc.bg}"/>`,
                `<text x="77" y="${cursorY + 24}" text-anchor="middle" font-family="${MONO_STACK}" font-size="10" font-weight="700" fill="${tc.fg}">${escXml(cell.type.toUpperCase())}</text>`,
                `<text x="116" y="${cursorY + 24}" font-family="${MONO_STACK}" font-size="12" font-weight="700" fill="#0f172a">${escXml(clip(cell.name || cell.id, 26))}</text>`,
                `<text x="330" y="${cursorY + 24}" font-family="${MONO_STACK}" font-size="11.5" fill="#475569">${escXml(clip(srcPreview, 62))}</text>`,
                `<text x="48" y="${cursorY + 50}" font-family="${FONT_STACK}" font-size="12" font-weight="600" fill="${cell.outputKind === "error" ? "#dc2626" : "#059669"}">${escXml(clip(outLine, 96))}</text>`,
            );
            cursorY += cardH + 10;
        }

        const height = Math.max(360, cursorY + 32);
        return {
            unitId,
            kind: "notebook",
            width,
            height,
            svg: frameSvg(
                width,
                height,
                spec.title,
                `Data Notebook (SQL + JS DAG) · ${spec.cells.length} cells · ${(spec.params ?? []).length} params`,
                lint,
                parts,
                options.showLintOverlay,
            ),
            lint,
            metadata: {cellCount: spec.cells.length, paramCount: (spec.params ?? []).length},
        };
    }

    if (kind === "form") {
        const unit = workspace.openUnit(unitId);
        if (!(unit instanceof DocUnit)) return null;
        const form = new FormFacade(workspace, unit);
        const spec = form.getSpec();
        const responses = form.listResponses();
        const lint = lintFormUnit(workspace, unit);
        const width = 900;
        const fields = spec.fields.slice(0, 10);
        const parts: string[] = [];
        let cursorY = 96;

        for (const f of fields) {
            if (f.type === "page_break") {
                parts.push(
                    `<line x1="48" y1="${cursorY + 14}" x2="${width - 48}" y2="${cursorY + 14}" stroke="#cbd5e1" stroke-dasharray="6 4"/>`,
                    `<text x="${width / 2}" y="${cursorY + 18}" text-anchor="middle" font-family="${FONT_STACK}" font-size="11" font-weight="700" fill="#64748b">PAGE BREAK · ${escXml(clip(f.label, 36))}</text>`,
                );
                cursorY += 32;
                continue;
            }
            const reqMark = f.required ? " *" : "";
            const metaBits = [
                f.type.toUpperCase(),
                f.options?.length ? `options: ${f.options.join("/")}` : "",
                f.conditionFieldId ? `if ${f.conditionFieldId} ${f.conditionOp ?? "="} ${f.conditionValue ?? ""}` : "",
            ]
                .filter(Boolean)
                .join(" · ");
            parts.push(
                `<rect x="36" y="${cursorY}" width="${width - 72}" height="48" rx="8" fill="#fafafa" stroke="#e2e8f0"/>`,
                `<text x="52" y="${cursorY + 21}" font-family="${FONT_STACK}" font-size="13" font-weight="700" fill="#0f172a">${escXml(clip(`${f.label}${reqMark}`, 44))}</text>`,
                `<text x="52" y="${cursorY + 38}" font-family="${MONO_STACK}" font-size="10.5" fill="#64748b">${escXml(clip(metaBits, 88))}</text>`,
            );
            cursorY += 56;
        }

        const targetId = spec.targetDatabaseId || spec.targetSheetId || "auto";
        const height = Math.max(340, cursorY + 36);
        return {
            unitId,
            kind: "form",
            width,
            height,
            svg: frameSvg(
                width,
                height,
                spec.title,
                `Form Builder · ${spec.fields.filter(f => f.type !== "page_break").length} fields · ${responses.length} responses → ${targetId}`,
                lint,
                parts,
                options.showLintOverlay,
            ),
            lint,
            metadata: {
                fieldCount: spec.fields.length,
                responseCount: responses.length,
                targetId,
            },
        };
    }

    if (kind === "spec") {
        const unit = workspace.openUnit(unitId);
        if (!(unit instanceof DocUnit)) return null;
        const specFacade = new SpecFacade(workspace, unit);
        const doc = specFacade.getSpec();
        const specLint = specFacade.lint();
        const lint = lintSpecUnit(workspace, unit);
        const width = 960;
        const parts: string[] = [];

        // Header readiness & sign-off status bar
        parts.push(
            `<rect x="36" y="94" width="${width - 72}" height="40" rx="8" fill="#f8fafc" stroke="#e2e8f0"/>`,
            `<text x="52" y="119" font-family="${MONO_STACK}" font-size="12" font-weight="700" fill="#0f172a">${escXml(doc.header.specKey)} · ${escXml(doc.header.templateKind.toUpperCase())} · status: ${escXml(doc.header.status)} · Readiness ${specLint.readinessScore}%</text>`,
        );
        let sx = width - 52;
        for (const so of [...doc.signoffs].reverse().slice(0, 4)) {
            const bg = so.status === "approved" ? "#dcfce7" : so.status === "changes_requested" ? "#fee2e2" : "#f1f5f9";
            const fg = so.status === "approved" ? "#15803d" : so.status === "changes_requested" ? "#b91c1c" : "#475569";
            const pill = `${so.role}:${so.status}`;
            const pw = Math.max(76, pill.length * 6.8 + 16);
            sx -= pw;
            parts.push(
                `<rect x="${sx.toFixed(1)}" y="102" width="${pw.toFixed(1)}" height="24" rx="12" fill="${bg}"/>`,
                `<text x="${(sx + pw / 2).toFixed(1)}" y="118" text-anchor="middle" font-family="${MONO_STACK}" font-size="10" font-weight="700" fill="${fg}">${escXml(pill)}</text>`,
            );
            sx -= 8;
        }

        let cursorY = 148;
        for (const req of doc.requirements.slice(0, 6)) {
            const acDone = req.acceptanceCriteria.filter(a => a.done).length;
            const acTotal = req.acceptanceCriteria.length;
            parts.push(
                `<rect x="36" y="${cursorY}" width="${width - 72}" height="42" rx="8" fill="#ffffff" stroke="#cbd5e1"/>`,
                `<rect x="48" y="${cursorY + 10}" width="78" height="22" rx="6" fill="#eff6ff"/>`,
                `<text x="87" y="${cursorY + 25}" text-anchor="middle" font-family="${MONO_STACK}" font-size="10.5" font-weight="700" fill="#1d4ed8">${escXml(req.reqId)}</text>`,
                `<text x="138" y="${cursorY + 26}" font-family="${FONT_STACK}" font-size="12.5" font-weight="600" fill="#0f172a">${escXml(clip(req.title, 48))}</text>`,
                `<text x="${width - 52}" y="${cursorY + 25}" text-anchor="end" font-family="${MONO_STACK}" font-size="11" fill="#64748b">${escXml(req.priority)} · ${escXml(req.status)} · AC ${acDone}/${acTotal}</text>`,
            );
            cursorY += 50;
        }

        for (const sec of doc.sections.slice(0, 4)) {
            parts.push(
                `<rect x="36" y="${cursorY}" width="${width - 72}" height="34" rx="7" fill="#fafafa" stroke="#e2e8f0"/>`,
                `<text x="52" y="${cursorY + 22}" font-family="${FONT_STACK}" font-size="12" font-weight="700" fill="#334155">§ ${escXml(clip(sec.title, 30))}</text>`,
                `<text x="290" y="${cursorY + 22}" font-family="${FONT_STACK}" font-size="11.5" fill="#64748b">${escXml(clip(sec.body.replace(/\s+/g, " ").trim() || "(empty)", 66))}</text>`,
            );
            cursorY += 40;
        }

        const height = Math.max(380, cursorY + 32);
        return {
            unitId,
            kind: "spec",
            width,
            height,
            svg: frameSvg(
                width,
                height,
                doc.header.title,
                `Spec Studio · ${doc.sections.length} sections · ${doc.requirements.length} requirements · ${doc.decisions.length} decisions`,
                lint,
                parts,
                options.showLintOverlay,
            ),
            lint,
            metadata: {
                specKey: doc.header.specKey,
                readinessScore: specLint.readinessScore,
                sectionCount: doc.sections.length,
                requirementCount: doc.requirements.length,
            },
        };
    }

    if (kind === "workflow") {
        const wf = new WorkflowFacade(workspace, unitId);
        const spec = wf.getSpec();
        const topo = wf.topologicalOrder();
        const lint = wf.lint();
        const width = Math.max(960, ...spec.nodes.map(n => n.x + 250));
        const height = Math.max(480, ...spec.nodes.map(n => n.y + 190));
        const nodeMap = new Map(spec.nodes.map(n => [n.id, n]));
        const parts: string[] = [
            `<defs><marker id="wf-arr" markerWidth="10" markerHeight="10" refX="8" refY="3" orient="auto"><path d="M0,0 L0,6 L9,3 z" fill="#64748b"/></marker></defs>`,
        ];
        for (const e of spec.edges) {
            const from = nodeMap.get(e.fromNodeId);
            const to = nodeMap.get(e.toNodeId);
            if (!from || !to) continue;
            const x1 = from.x + 190;
            const y1 = from.y + 126;
            const x2 = to.x;
            const y2 = to.y + 126;
            const mx = (x1 + x2) / 2;
            parts.push(
                `<path d="M ${x1} ${y1} C ${mx} ${y1}, ${mx} ${y2}, ${x2} ${y2}" fill="none" stroke="#64748b" stroke-width="2" marker-end="url(#wf-arr)"/>`,
            );
            if (e.conditionLabel) {
                parts.push(
                    `<text x="${mx}" y="${(y1 + y2) / 2 - 6}" text-anchor="middle" font-family="${MONO_STACK}" font-size="10.5" fill="#475569">${escXml(e.conditionLabel)}</text>`,
                );
            }
        }
        const colors: Record<string, {bg: string; border: string}> = {
            trigger: {bg: "#eff6ff", border: "#3b82f6"},
            action: {bg: "#f4f4f5", border: "#52525b"},
            condition: {bg: "#fffbeb", border: "#d97706"},
            transform: {bg: "#ecfdf5", border: "#059669"},
            ai_agent: {bg: "#f5f3ff", border: "#7c3aed"},
            deploy: {bg: "#fef2f2", border: "#dc2626"},
        };
        for (const n of spec.nodes) {
            const c = colors[n.type] ?? colors.action;
            const y = n.y + 92;
            parts.push(
                `<rect x="${n.x}" y="${y}" width="190" height="68" rx="10" fill="${c.bg}" stroke="${c.border}" stroke-width="1.6"/>`,
                `<text x="${n.x + 12}" y="${y + 22}" font-family="${MONO_STACK}" font-size="10" font-weight="700" fill="${c.border}">${escXml(n.type.toUpperCase())} · ${escXml(n.id)}</text>`,
                `<text x="${n.x + 12}" y="${y + 44}" font-family="${FONT_STACK}" font-size="13" font-weight="600" fill="#0f172a">${escXml(clip(n.label, 22))}</text>`,
            );
        }
        const orderText = topo.hasCycle
            ? `Cycle detected: ${topo.cycleNodeIds.join(" -> ")}`
            : topo.orderedNodeIds.map(id => nodeMap.get(id)?.label ?? id).join(" → ");
        parts.push(
            `<rect x="36" y="${height - 64}" width="${width - 72}" height="32" rx="8" fill="#f1f5f9"/>`,
            `<text x="50" y="${height - 44}" font-family="${MONO_STACK}" font-size="11.5" fill="#334155">Execution Order: ${escXml(clip(orderText || "(empty)", 96))}</text>`,
        );
        return {
            unitId,
            kind: "workflow",
            width,
            height,
            svg: frameSvg(width, height, spec.header.title, `Workflow DAG · trigger: ${spec.header.triggerMode} · ${spec.nodes.length} nodes · ${spec.edges.length} edges`, lint, parts, options.showLintOverlay),
            lint,
            metadata: {nodeCount: spec.nodes.length, edgeCount: spec.edges.length, hasCycle: topo.hasCycle},
        };
    }

    if (kind === "diagram") {
        const diag = new DiagramFacade(workspace, unitId);
        const spec = diag.getSpec();
        const lint = diag.lint();
        const width = Math.max(940, ...spec.nodes.map(n => n.x + 240));
        const height = Math.max(460, ...spec.nodes.map(n => n.y + 180));
        const nodeMap = new Map(spec.nodes.map(n => [n.id, n]));
        const parts: string[] = [
            `<defs><marker id="dg-arr" markerWidth="10" markerHeight="10" refX="8" refY="3" orient="auto"><path d="M0,0 L0,6 L9,3 z" fill="#52525b"/></marker></defs>`,
        ];
        for (const e of spec.edges) {
            const from = nodeMap.get(e.fromNodeId);
            const to = nodeMap.get(e.toNodeId);
            if (!from || !to) continue;
            const x1 = from.x + 170;
            const y1 = from.y + 124;
            const x2 = to.x;
            const y2 = to.y + 124;
            const mx = (x1 + x2) / 2;
            const dash = e.style === "dashed" ? `stroke-dasharray="6 4"` : "";
            parts.push(
                `<path d="M ${x1} ${y1} C ${mx} ${y1}, ${mx} ${y2}, ${x2} ${y2}" fill="none" stroke="#52525b" stroke-width="1.8" ${dash} marker-end="url(#dg-arr)"/>`,
            );
            if (e.label) {
                parts.push(
                    `<text x="${mx}" y="${(y1 + y2) / 2 - 6}" text-anchor="middle" font-family="${FONT_STACK}" font-size="11" fill="#475569">${escXml(e.label)}</text>`,
                );
            }
        }
        for (const n of spec.nodes) {
            const y = n.y + 92;
            const rx = n.shape === "rounded" || n.shape === "cylinder" ? 16 : 8;
            parts.push(
                `<rect x="${n.x}" y="${y}" width="170" height="64" rx="${rx}" fill="${escXml(n.fill)}" stroke="${escXml(n.stroke)}" stroke-width="1.6"/>`,
                `<text x="${n.x + 12}" y="${y + 22}" font-family="${MONO_STACK}" font-size="10" font-weight="700" fill="#64748b">${escXml(n.shape.toUpperCase())} · ${escXml(n.id)}</text>`,
                `<text x="${n.x + 12}" y="${y + 44}" font-family="${FONT_STACK}" font-size="13" font-weight="600" fill="#0f172a">${escXml(clip(n.label, 20))}</text>`,
            );
        }
        return {
            unitId,
            kind: "diagram",
            width,
            height,
            svg: frameSvg(width, height, spec.header.title, `Diagram (${spec.header.diagramType} · ${spec.header.direction}) · ${spec.nodes.length} nodes · ${spec.edges.length} edges`, lint, parts, options.showLintOverlay),
            lint,
            metadata: {nodeCount: spec.nodes.length, edgeCount: spec.edges.length, diagramType: spec.header.diagramType},
        };
    }

    if (kind === "dashboard") {
        const dash = new DashboardFacade(workspace, unitId);
        const spec = dash.getSpec();
        const widgets = dash.resolveWidgets();
        const lint = dash.lint();
        const width = 960;
        const innerW = width - 72;
        const colW = innerW / 12;
        const parts: string[] = [];
        let colCursor = 0;
        let rowY = 98;
        let rowMaxH = 0;
        for (const w of widgets) {
            const span = Math.max(3, Math.min(12, w.colSpan));
            if (colCursor + span > 12) {
                colCursor = 0;
                rowY += rowMaxH + 14;
                rowMaxH = 0;
            }
            const cardX = 36 + colCursor * colW;
            const cardW = span * colW - 10;
            const cardH = w.kind === "bar_chart" || w.kind === "line_chart" ? 156 : 108;
            parts.push(
                `<rect x="${cardX.toFixed(1)}" y="${rowY}" width="${cardW.toFixed(1)}" height="${cardH}" rx="10" fill="#fafafa" stroke="#e2e8f0" stroke-width="1.2"/>`,
                `<text x="${(cardX + 14).toFixed(1)}" y="${rowY + 24}" font-family="${FONT_STACK}" font-size="12" font-weight="600" fill="#64748b">${escXml(clip(w.title, 28))}</text>`,
            );
            if (w.kind === "kpi" || w.kind === "status") {
                parts.push(
                    `<text x="${(cardX + 14).toFixed(1)}" y="${rowY + 62}" font-family="${FONT_STACK}" font-size="22" font-weight="700" fill="#0f172a">${escXml(clip(w.resolvedValue || "-", 20))}</text>`,
                );
                if (w.delta || (w.sourceUnitId && w.sourceRef)) {
                    const sub = [w.delta, w.sourceUnitId && w.sourceRef ? `${w.sourceUnitId}!${w.sourceRef}` : ""].filter(Boolean).join(" · ");
                    parts.push(
                        `<text x="${(cardX + 14).toFixed(1)}" y="${rowY + 86}" font-family="${MONO_STACK}" font-size="10.5" fill="${w.bindingError ? "#dc2626" : "#059669"}">${escXml(clip(sub, 34))}</text>`,
                    );
                }
            } else if (w.data.length > 0) {
                const maxV = Math.max(1, ...w.data.map(d => d.value));
                const slot = (cardW - 28) / w.data.length;
                const barW = Math.max(12, Math.min(36, slot * 0.55));
                w.data.forEach((pt, idx) => {
                    const bh = Math.max(6, Math.round((pt.value / maxV) * 80));
                    const bx = cardX + 14 + idx * slot + (slot - barW) / 2;
                    const by = rowY + cardH - 28 - bh;
                    parts.push(
                        `<rect x="${bx.toFixed(1)}" y="${by}" width="${barW.toFixed(1)}" height="${bh}" rx="4" fill="#18181b"/>`,
                        `<text x="${(bx + barW / 2).toFixed(1)}" y="${rowY + cardH - 12}" text-anchor="middle" font-family="${FONT_STACK}" font-size="10" fill="#64748b">${escXml(clip(pt.label, 8))}</text>`,
                    );
                });
            }
            colCursor += span;
            rowMaxH = Math.max(rowMaxH, cardH);
        }
        const height = Math.max(420, rowY + rowMaxH + 40);
        return {
            unitId,
            kind: "dashboard",
            width,
            height,
            svg: frameSvg(width, height, spec.header.title, `Live KPI Dashboard · ${widgets.length} widgets`, lint, parts, options.showLintOverlay),
            lint,
            metadata: {widgetCount: widgets.length},
        };
    }

    if (kind === "design") {
        const ds = new DesignFacade(workspace, unitId);
        const spec = ds.getSpec();
        const lint = ds.lint();
        const width = 960;
        const parts: string[] = [];
        let cursorX = 36;
        let maxH = 340;
        for (const frame of spec.frames.slice(0, 2)) {
            const fw = Math.min(frame.width, 410);
            const fh = Math.min(frame.height, 420);
            maxH = Math.max(maxH, fh + 40);
            parts.push(
                `<text x="${cursorX}" y="106" font-family="${FONT_STACK}" font-size="12" font-weight="600" fill="#475569">${escXml(frame.name)} (${frame.width}×${frame.height})</text>`,
                `<rect x="${cursorX}" y="114" width="${fw}" height="${fh}" rx="10" fill="${escXml(frame.background)}" stroke="#cbd5e1" stroke-width="1.4"/>`,
            );
            for (const layer of spec.layers.filter(l => l.frameId === frame.id)) {
                const lx = cursorX + Math.min(layer.x, fw - 40);
                const ly = 114 + Math.min(layer.y, fh - 28);
                const lw = Math.min(layer.width, fw - (lx - cursorX) - 8);
                const lh = Math.min(layer.height, fh - (ly - 114) - 8);
                parts.push(
                    `<rect x="${lx}" y="${ly}" width="${Math.max(24, lw)}" height="${Math.max(20, lh)}" rx="${layer.radius}" fill="${escXml(layer.fill)}" stroke="${escXml(layer.stroke)}" stroke-width="1"/>`,
                    `<text x="${lx + 10}" y="${ly + Math.max(20, lh) / 2 + 4}" font-family="${FONT_STACK}" font-size="12" font-weight="600" fill="${layer.kind === "button" ? "#ffffff" : "#0f172a"}">${escXml(clip(layer.text || layer.name, 26))}</text>`,
                );
            }
            cursorX += fw + 28;
        }
        const height = Math.max(460, 140 + maxH);
        return {
            unitId,
            kind: "design",
            width,
            height,
            svg: frameSvg(width, height, spec.header.title, `Design Canvas · ${spec.frames.length} frames · ${spec.layers.length} layers · ${spec.tokens.length} tokens`, lint, parts, options.showLintOverlay),
            lint,
            metadata: {frameCount: spec.frames.length, layerCount: spec.layers.length, tokenCount: spec.tokens.length},
        };
    }

    if (kind === "schedule") {
        const sch = new ScheduleFacade(workspace, unitId);
        const spec = sch.getSpec();
        const lint = sch.lint();
        const width = 960;
        const items = spec.items.slice(0, 12);
        const parts: string[] = [];
        items.forEach((item, idx) => {
            const y = 98 + idx * 42;
            parts.push(
                `<rect x="36" y="${y}" width="${width - 72}" height="34" rx="7" fill="#fafafa" stroke="#e2e8f0"/>`,
                `<rect x="46" y="${y + 7}" width="72" height="20" rx="10" fill="${escXml(item.color)}"/>`,
                `<text x="82" y="${y + 21}" text-anchor="middle" font-family="${MONO_STACK}" font-size="9.5" font-weight="700" fill="#ffffff">${escXml(item.kind.toUpperCase())}</text>`,
                `<text x="130" y="${y + 21}" font-family="${FONT_STACK}" font-size="13" font-weight="600" fill="#0f172a">${escXml(clip(item.title, 34))}</text>`,
                `<text x="${width - 50}" y="${y + 21}" text-anchor="end" font-family="${MONO_STACK}" font-size="11" fill="#64748b">${escXml(item.startDate)} → ${escXml(item.endDate)} · ${item.progress}%</text>`,
            );
        });
        const height = Math.max(360, 120 + items.length * 42);
        return {
            unitId,
            kind: "schedule",
            width,
            height,
            svg: frameSvg(width, height, spec.header.title, `Schedule (${spec.header.timezone}) · ${spec.items.length} items`, lint, parts, options.showLintOverlay),
            lint,
            metadata: {itemCount: spec.items.length},
        };
    }

    if (kind === "issue") {
        const tracker = new IssueTrackerFacade(workspace, unitId);
        const spec = tracker.getSpec();
        const lint = tracker.lint();
        const width = 980;
        const cols = [
            {status: "backlog", label: "Backlog", color: "#71717a"},
            {status: "todo", label: "To Do", color: "#2563eb"},
            {status: "in_progress", label: "In Progress", color: "#d97706"},
            {status: "in_review", label: "In Review", color: "#7c3aed"},
            {status: "done", label: "Done", color: "#059669"},
        ] as const;
        const colW = (width - 72 - 4 * 10) / 5;
        const parts: string[] = [];
        let maxColCards = 0;
        cols.forEach((col, cIdx) => {
            const cx = 36 + cIdx * (colW + 10);
            const colIssues = spec.issues.filter(i => i.status === col.status).slice(0, 6);
            maxColCards = Math.max(maxColCards, colIssues.length);
            parts.push(
                `<rect x="${cx.toFixed(1)}" y="98" width="${colW.toFixed(1)}" height="${Math.max(180, 44 + colIssues.length * 64)}" rx="8" fill="#f8fafc" stroke="#e2e8f0"/>`,
                `<circle cx="${(cx + 14).toFixed(1)}" cy="116" r="4" fill="${col.color}"/>`,
                `<text x="${(cx + 24).toFixed(1)}" y="120" font-family="${FONT_STACK}" font-size="12" font-weight="700" fill="#0f172a">${col.label} (${colIssues.length})</text>`,
            );
            colIssues.forEach((iss, rIdx) => {
                const cy = 132 + rIdx * 64;
                parts.push(
                    `<rect x="${(cx + 8).toFixed(1)}" y="${cy}" width="${(colW - 16).toFixed(1)}" height="56" rx="6" fill="#ffffff" stroke="#cbd5e1"/>`,
                    `<text x="${(cx + 16).toFixed(1)}" y="${cy + 18}" font-family="${MONO_STACK}" font-size="10" font-weight="700" fill="#64748b">${escXml(iss.key)} · ${escXml(iss.priority)}</text>`,
                    `<text x="${(cx + 16).toFixed(1)}" y="${cy + 38}" font-family="${FONT_STACK}" font-size="11.5" font-weight="600" fill="#0f172a">${escXml(clip(iss.title, 18))}</text>`,
                );
            });
        });
        const height = Math.max(360, 168 + maxColCards * 64);
        return {
            unitId,
            kind: "issue",
            width,
            height,
            svg: frameSvg(width, height, spec.header.title, `Issue Tracker (${spec.header.projectKey}) · ${spec.issues.length} issues`, lint, parts, options.showLintOverlay),
            lint,
            metadata: {issueCount: spec.issues.length, sprintCount: spec.sprints.length},
        };
    }

    if (kind === "flags") {
        const fl = new FlagsFacade(workspace, unitId);
        const spec = fl.getSpec();
        const lint = fl.lint();
        const width = 920;
        const flags = spec.flags.slice(0, 10);
        const parts: string[] = [];
        flags.forEach((f, idx) => {
            const y = 98 + idx * 46;
            parts.push(
                `<rect x="36" y="${y}" width="${width - 72}" height="38" rx="8" fill="#fafafa" stroke="#e2e8f0"/>`,
                `<text x="50" y="${y + 23}" font-family="${MONO_STACK}" font-size="12.5" font-weight="700" fill="#0f172a">${escXml(clip(f.key, 28))}</text>`,
                `<text x="320" y="${y + 23}" font-family="${FONT_STACK}" font-size="12" fill="#64748b">${escXml(clip(f.description || f.owner || "", 32))}</text>`,
                `<text x="${width - 150}" y="${y + 23}" text-anchor="end" font-family="${MONO_STACK}" font-size="11.5" fill="#334155">${f.rolloutPct}%</text>`,
                `<rect x="${width - 130}" y="${y + 9}" width="72" height="20" rx="10" fill="${f.enabled ? "#059669" : "#94a3b8"}"/>`,
                `<text x="${width - 94}" y="${y + 23}" text-anchor="middle" font-family="${MONO_STACK}" font-size="10.5" font-weight="700" fill="#ffffff">${f.enabled ? "ON" : "OFF"}</text>`,
            );
        });
        const height = Math.max(340, 124 + flags.length * 46);
        return {
            unitId,
            kind: "flags",
            width,
            height,
            svg: frameSvg(width, height, spec.title, `Feature Flags · envs: ${spec.environments.join(", ")} · ${spec.flags.length} flags`, lint, parts, options.showLintOverlay),
            lint,
            metadata: {flagCount: spec.flags.length},
        };
    }

    if (kind === "api") {
        const api = new ApiSpecFacade(workspace, unitId);
        const spec = api.getSpec();
        const lint = api.lint();
        const width = 920;
        const eps = spec.endpoints.slice(0, 12);
        const methodColor: Record<string, string> = {
            GET: "#2563eb",
            POST: "#059669",
            PUT: "#d97706",
            PATCH: "#7c3aed",
            DELETE: "#dc2626",
        };
        const parts: string[] = [];
        eps.forEach((ep, idx) => {
            const y = 98 + idx * 42;
            const mc = methodColor[ep.method] ?? "#2563eb";
            parts.push(
                `<rect x="36" y="${y}" width="${width - 72}" height="34" rx="7" fill="#fafafa" stroke="#e2e8f0"/>`,
                `<rect x="46" y="${y + 7}" width="58" height="20" rx="5" fill="${mc}"/>`,
                `<text x="75" y="${y + 21}" text-anchor="middle" font-family="${MONO_STACK}" font-size="10.5" font-weight="700" fill="#ffffff">${escXml(ep.method)}</text>`,
                `<text x="116" y="${y + 21}" font-family="${MONO_STACK}" font-size="12.5" font-weight="700" fill="#0f172a">${escXml(clip(ep.path, 34))}</text>`,
                `<text x="440" y="${y + 21}" font-family="${FONT_STACK}" font-size="12" fill="#64748b">${escXml(clip(ep.summary, 34))}</text>`,
                `<text x="${width - 52}" y="${y + 21}" text-anchor="end" font-family="${MONO_STACK}" font-size="11" fill="#475569">${escXml(ep.auth)}</text>`,
            );
        });
        const height = Math.max(340, 124 + eps.length * 42);
        return {
            unitId,
            kind: "api",
            width,
            height,
            svg: frameSvg(width, height, spec.header.title, `OpenAPI 3.1.0 · v${spec.header.version} · ${spec.header.baseUrl} · ${spec.endpoints.length} endpoints`, lint, parts, options.showLintOverlay),
            lint,
            metadata: {endpointCount: spec.endpoints.length, version: spec.header.version},
        };
    }

    if (kind === "timeline") {
        const tl = new TimelineFacade(workspace, unitId);
        const spec = tl.getSpec();
        const lint = tl.lint();
        const width = 940;
        const tracks = spec.tracks.slice(0, 6);
        const spanMs = Math.max(10_000, spec.totalDurationMs + 2000);
        const trackAreaW = width - 210;
        const parts: string[] = [];
        tracks.forEach((tr, idx) => {
            const y = 98 + idx * 54;
            parts.push(
                `<rect x="36" y="${y}" width="${width - 72}" height="46" rx="7" fill="#fafafa" stroke="#e2e8f0"/>`,
                `<text x="48" y="${y + 22}" font-family="${FONT_STACK}" font-size="12" font-weight="700" fill="#0f172a">${escXml(clip(tr.name, 16))}</text>`,
                `<text x="48" y="${y + 37}" font-family="${MONO_STACK}" font-size="10" fill="#64748b">${escXml(tr.kind)}</text>`,
                `<line x1="166" y1="${y}" x2="166" y2="${y + 46}" stroke="#e2e8f0"/>`,
            );
            for (const c of spec.clips.filter(cl => cl.trackId === tr.id)) {
                const cx = 172 + (c.startMs / spanMs) * trackAreaW;
                const cw = Math.max(40, (c.durationMs / spanMs) * trackAreaW);
                parts.push(
                    `<rect x="${cx.toFixed(1)}" y="${y + 7}" width="${Math.min(cw, width - 42 - cx).toFixed(1)}" height="32" rx="6" fill="${escXml(c.color)}"/>`,
                    `<text x="${(cx + 8).toFixed(1)}" y="${y + 27}" font-family="${FONT_STACK}" font-size="11" font-weight="600" fill="#ffffff">${escXml(clip(c.text || c.label, 20))}</text>`,
                );
            }
        });
        const height = Math.max(340, 126 + tracks.length * 54);
        return {
            unitId,
            kind: "timeline",
            width,
            height,
            svg: frameSvg(width, height, spec.header.title, `Timeline (${spec.header.resolution} · ${spec.header.fps}fps) · ${spec.tracks.length} tracks · ${spec.clips.length} clips`, lint, parts, options.showLintOverlay),
            lint,
            metadata: {trackCount: spec.tracks.length, clipCount: spec.clips.length, totalDurationMs: spec.totalDurationMs},
        };
    }

    return null;
}
