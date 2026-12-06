import type {Workspace} from "@barocss/office-core";
import {createOffice} from "@barocss/office-sdk";

export interface WorkspaceSearchHit {
    unitId: string;
    appKind: string;
    badge: string;
    snippet: string;
    location: string;
}

const NON_DOC_KINDS = new Set([
    "workflow",
    "flags",
    "api",
    "timeline",
    "diagram",
    "dashboard",
    "design",
    "issue",
    "schedule",
]);

function inferAppKind(unitId: string, unitKind: string): string {
    if (NON_DOC_KINDS.has(unitKind)) return unitKind;
    if (unitKind === "sheet") return "sheet";
    if (unitKind === "slide") {
        return unitId.startsWith("board-") ? "board" : "slide";
    }
    if (unitId.startsWith("form-")) return "form";
    if (unitId.startsWith("db-")) return "database";
    if (unitId.startsWith("nb-")) return "notebook";
    if (unitId.startsWith("spec-")) return "spec";
    return "doc";
}

export function searchWorkspaceAllDomains(
    ws: Workspace,
    rawQuery: string,
    limit = 12,
): WorkspaceSearchHit[] {
    const q = rawQuery.trim().toLowerCase();
    if (!q) return [];

    const office = createOffice(ws);
    const hits: WorkspaceSearchHit[] = [];
    const seen = new Set<string>();

    const pushHit = (hit: WorkspaceSearchHit) => {
        if (hits.length >= limit) return;
        const key = `${hit.unitId}:${hit.location}:${hit.snippet}`;
        if (seen.has(key)) return;
        seen.add(key);
        hits.push(hit);
    };

    // 1. Match unit titles & IDs across all 17 domains
    for (const meta of ws.listUnits()) {
        if (hits.length >= limit) break;
        const appKind = inferAppKind(meta.id, meta.kind);
        if (`${meta.title} ${meta.id} ${appKind}`.toLowerCase().includes(q)) {
            pushHit({
                unitId: meta.id,
                appKind,
                badge: appKind.toUpperCase(),
                snippet: meta.title || meta.id,
                location: `/${appKind}/${meta.id}`,
            });
        }
    }

    // 2. Deep entity search across all 9 v2.2.0 non-doc domains
    for (const meta of ws.listUnits()) {
        if (hits.length >= limit) break;
        try {
            if (meta.kind === "workflow") {
                const spec = office.workflow(meta.id).getSpec();
                for (const node of spec.nodes) {
                    if (`${node.label} ${node.type} ${node.id}`.toLowerCase().includes(q)) {
                        pushHit({unitId: meta.id, appKind: "workflow", badge: "WORKFLOW", snippet: `${node.label} (${node.type})`, location: node.id});
                    }
                }
            } else if (meta.kind === "flags") {
                const spec = office.flags(meta.id).getSpec();
                for (const flag of spec.flags) {
                    if (`${flag.key} ${flag.description} ${flag.owner}`.toLowerCase().includes(q)) {
                        pushHit({unitId: meta.id, appKind: "flags", badge: "FLAGS", snippet: `${flag.key} — ${flag.rolloutPct}%`, location: flag.owner || "flag"});
                    }
                }
            } else if (meta.kind === "api") {
                const spec = office.api(meta.id).getSpec();
                for (const ep of spec.endpoints) {
                    if (`${ep.method} ${ep.path} ${ep.summary}`.toLowerCase().includes(q)) {
                        pushHit({unitId: meta.id, appKind: "api", badge: "API", snippet: `${ep.method} ${ep.path} — ${ep.summary}`, location: ep.method});
                    }
                }
            } else if (meta.kind === "timeline") {
                const spec = office.timeline(meta.id).getSpec();
                for (const clip of spec.clips) {
                    if (`${clip.label} ${clip.text}`.toLowerCase().includes(q)) {
                        pushHit({unitId: meta.id, appKind: "timeline", badge: "TIMELINE", snippet: clip.text || clip.label, location: `${clip.startMs}ms`});
                    }
                }
            } else if (meta.kind === "diagram") {
                const spec = office.diagram(meta.id).getSpec();
                for (const node of spec.nodes) {
                    if (`${node.label} ${node.id}`.toLowerCase().includes(q)) {
                        pushHit({unitId: meta.id, appKind: "diagram", badge: "DIAGRAM", snippet: node.label, location: node.shape});
                    }
                }
            } else if (meta.kind === "dashboard") {
                const spec = office.dashboard(meta.id).getSpec();
                for (const w of spec.widgets) {
                    if (`${w.title} ${w.value} ${w.sourceUnitId}`.toLowerCase().includes(q)) {
                        pushHit({unitId: meta.id, appKind: "dashboard", badge: "DASHBOARD", snippet: `${w.title} (${w.value})`, location: w.kind});
                    }
                }
            } else if (meta.kind === "design") {
                const spec = office.design(meta.id).getSpec();
                for (const tok of spec.tokens) {
                    if (`${tok.name} ${tok.value}`.toLowerCase().includes(q)) {
                        pushHit({unitId: meta.id, appKind: "design", badge: "DESIGN", snippet: `${tok.name}: ${tok.value}`, location: "token"});
                    }
                }
                for (const layer of spec.layers) {
                    if (`${layer.name} ${layer.text}`.toLowerCase().includes(q)) {
                        pushHit({unitId: meta.id, appKind: "design", badge: "DESIGN", snippet: layer.text || layer.name, location: layer.kind});
                    }
                }
            } else if (meta.kind === "issue") {
                const spec = office.issue(meta.id).getSpec();
                for (const iss of spec.issues) {
                    if (`${iss.key} ${iss.title} ${iss.assignee} ${iss.status}`.toLowerCase().includes(q)) {
                        pushHit({unitId: meta.id, appKind: "issue", badge: "ISSUE", snippet: `${iss.key} ${iss.title}`, location: iss.status});
                    }
                }
            } else if (meta.kind === "schedule") {
                const spec = office.schedule(meta.id).getSpec();
                for (const item of spec.items) {
                    if (`${item.title} ${item.owner} ${item.track}`.toLowerCase().includes(q)) {
                        pushHit({unitId: meta.id, appKind: "schedule", badge: "SCHEDULE", snippet: item.title, location: item.startDate});
                    }
                }
            }
        } catch {
            // Skip unreadable or uninitialized units cleanly
        }
    }

    // 3. Core doc/sheet/slide content search
    if (hits.length < limit) {
        try {
            const coreRes = office.search(q, Math.max(1, limit - hits.length));
            for (const hit of coreRes.hits) {
                const appKind = inferAppKind(hit.unitId, hit.kind);
                pushHit({
                    unitId: hit.unitId,
                    appKind,
                    badge: appKind.toUpperCase(),
                    snippet: hit.snippet,
                    location: hit.location,
                });
            }
        } catch {
            // Safe fallback
        }
    }

    return hits.slice(0, limit);
}
