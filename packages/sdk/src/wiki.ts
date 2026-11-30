import {DocUnit} from "@barocss/office-core";
import type {Workspace} from "@barocss/office-core";
import {extractNodeText} from "@barocss/office-doc";

export const WIKI_LINK_RE = /\[\[([^\[\]]+)\]\]/g;

export interface WikiLinkRef {
    raw: string;
    targetUnitId: string | null;
    targetTitle: string;
}

export interface WikiBacklink {
    fromUnitId: string;
    fromTitle: string;
    snippet: string;
}

export interface WikiPageSummary {
    unitId: string;
    title: string;
    parentId: string | null;
    excerpt: string;
    wordCount: number;
    outgoingLinks: WikiLinkRef[];
    backlinks: WikiBacklink[];
}

export interface WikiGraphReport {
    totalPages: number;
    totalLinks: number;
    brokenLinks: Array<{fromUnitId: string; targetRaw: string}>;
    pages: WikiPageSummary[];
}

/**
 * Extracts all `[[Page Title]]` or `[[unit-id]]` wiki links from plain text.
 */
export function extractWikiLinks(text: string): string[] {
    const found: string[] = [];
    const seen = new Set<string>();
    for (const m of text.matchAll(WIKI_LINK_RE)) {
        const target = m[1].trim();
        if (target && !seen.has(target)) {
            seen.add(target);
            found.push(target);
        }
    }
    return found;
}

/**
 * Builds a live interconnected Wiki knowledge graph across all `kind: "doc"` units in a Workspace:
 * resolves `[[wikilinks]]`, computes bidirectional backlinks, detects broken links, and infers hierarchy.
 */
export function buildWikiGraph(workspace: Workspace): WikiGraphReport {
    const docMetas = workspace.listUnits().filter(m => m.kind === "doc");
    const byId = new Map<string, {id: string; title: string; text: string}>();
    const byTitleLower = new Map<string, string>();

    for (const meta of docMetas) {
        const u = workspace.openUnit(meta.id);
        if (!(u instanceof DocUnit)) continue;
        const children = u.readModel().children ?? [];
        const text = children.map(c => extractNodeText(c)).join("\n");
        const title = meta.title?.trim() || meta.id;
        byId.set(meta.id, {id: meta.id, title, text});
        byTitleLower.set(title.toLowerCase(), meta.id);
        byTitleLower.set(meta.id.toLowerCase(), meta.id);
    }

    const backlinksMap = new Map<string, WikiBacklink[]>();
    const brokenLinks: Array<{fromUnitId: string; targetRaw: string}> = [];
    const outgoingMap = new Map<string, WikiLinkRef[]>();
    const parentMap = new Map<string, string | null>();
    let totalLinks = 0;

    for (const [id, info] of byId.entries()) {
        const rawLinks = extractWikiLinks(info.text);
        const refs: WikiLinkRef[] = [];

        // Support explicit parent annotation `상위: [[...]]` or `Parent: [[...]]`
        const parentMatch = /(?:상위|parent)\s*:\s*\[\[([^\[\]]+)\]\]/i.exec(info.text);
        let parentId: string | null = null;
        if (parentMatch) {
            const resolvedParent = byTitleLower.get(parentMatch[1].trim().toLowerCase()) ?? null;
            if (resolvedParent && resolvedParent !== id) parentId = resolvedParent;
        }
        parentMap.set(id, parentId);

        for (const raw of rawLinks) {
            const targetId = byTitleLower.get(raw.toLowerCase()) ?? null;
            totalLinks++;
            refs.push({
                raw,
                targetUnitId: targetId,
                targetTitle: targetId ? (byId.get(targetId)?.title ?? raw) : raw,
            });
            if (targetId && targetId !== id) {
                const lines = info.text.split("\n");
                const matchingLine = lines.find(l => l.includes(`[[${raw}]]`)) ?? info.text.slice(0, 90);
                const list = backlinksMap.get(targetId) ?? [];
                list.push({
                    fromUnitId: id,
                    fromTitle: info.title,
                    snippet: matchingLine.trim().slice(0, 100),
                });
                backlinksMap.set(targetId, list);
            } else if (!targetId) {
                brokenLinks.push({fromUnitId: id, targetRaw: raw});
            }
        }
        outgoingMap.set(id, refs);
    }

    const pages: WikiPageSummary[] = [...byId.values()].map(info => {
        const cleanLines = info.text
            .split("\n")
            .map(l => l.trim())
            .filter(Boolean);
        const excerpt = cleanLines.slice(0, 2).join(" ").slice(0, 120);
        const wordCount = info.text.trim() ? info.text.trim().split(/\s+/).length : 0;
        return {
            unitId: info.id,
            title: info.title,
            parentId: parentMap.get(info.id) ?? null,
            excerpt,
            wordCount,
            outgoingLinks: outgoingMap.get(info.id) ?? [],
            backlinks: backlinksMap.get(info.id) ?? [],
        };
    });

    return {
        totalPages: pages.length,
        totalLinks,
        brokenLinks,
        pages,
    };
}
