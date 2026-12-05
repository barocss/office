import type {Workspace} from "@barocss/office-core";
import {WorkflowFacade} from "./workflow.js";
import {FlagsFacade} from "./flags.js";
import {ApiSpecFacade} from "./api-spec.js";
import {TimelineFacade} from "./timeline.js";
import {DiagramFacade} from "./diagram.js";
import {DashboardFacade} from "./dashboard.js";
import {DesignFacade} from "./design.js";
import {IssueTrackerFacade} from "./issue.js";
import {ScheduleFacade} from "./schedule.js";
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
