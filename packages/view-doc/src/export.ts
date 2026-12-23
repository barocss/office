import type {NodeJSON, Run} from "@barocss/doc-sync";
import {extractNodeText} from "./diff.js";

export interface OutlineItem {
    blockIndex: number;
    level: 1 | 2 | 3;
    text: string;
}

export interface FindMatch {
    blockIndex: number;
    start: number;
    end: number;
}

/**
 * Extracts heading outline (H1/H2/H3) for Table of Contents navigation.
 */
export function extractOutline(model: NodeJSON): OutlineItem[] {
    const out: OutlineItem[] = [];
    const children = model.children ?? [];
    for (let i = 0; i < children.length; i++) {
        const node = children[i];
        if (node.type === "heading1" || node.type === "heading2" || node.type === "heading3") {
            const level = node.type === "heading1" ? 1 : node.type === "heading2" ? 2 : 3;
            const text = extractNodeText(node).trim();
            if (text) out.push({blockIndex: i, level, text});
        }
    }
    return out;
}

/**
 * Finds all case-insensitive text occurrences across top-level text blocks.
 */
export function findTextMatches(model: NodeJSON, query: string): FindMatch[] {
    const q = query.trim().toLowerCase();
    if (!q) return [];
    const matches: FindMatch[] = [];
    const children = model.children ?? [];
    for (let i = 0; i < children.length; i++) {
        const node = children[i];
        if (node.type === "divider" || node.type === "page-break") {
            continue;
        }
        const text = extractNodeText(node).toLowerCase();
        let pos = 0;
        while (pos <= text.length - q.length) {
            const idx = text.indexOf(q, pos);
            if (idx < 0) break;
            matches.push({blockIndex: i, start: idx, end: idx + q.length});
            pos = idx + Math.max(1, q.length);
        }
    }
    return matches;
}

function escapeHtml(text: string): string {
    return text
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;");
}

function runsToMarkdown(runs: readonly Run[] | undefined): string {
    if (!runs?.length) return "";
    return runs
        .map(run => {
            if (!("text" in run)) {
                if (run.type === "mention") {
                    const label = typeof run.attrs?.label === "string" && run.attrs.label ? run.attrs.label : "mention";
                    return `@${label}`;
                }
                if (run.type === "binding") {
                    const cached = typeof run.attrs?.cachedValue === "string" && run.attrs.cachedValue ? run.attrs.cachedValue : "";
                    const unitId = typeof run.attrs?.unitId === "string" ? run.attrs.unitId : "";
                    const ref = typeof run.attrs?.ref === "string" ? run.attrs.ref : "A1";
                    return cached || (unitId ? `{{${unitId}!${ref}}}` : `{{${ref}}}`);
                }
                if (run.type === "footnote") {
                    const note = typeof run.attrs?.content === "string" ? run.attrs.content : "";
                    return note ? `[${note}]` : "";
                }
                return "";
            }
            const m = run.marks ?? {};
            if (m.suggestion === "delete") return "";
            let out = run.text;
            if (!out) return "";
            if (m.code) out = `\`${out}\``;
            if (m.bold) out = `**${out}**`;
            if (m.italic) out = `*${out}*`;
            if (m.strike) out = `~~${out}~~`;
            if (typeof m.link === "string" && m.link) out = `[${out}](${m.link})`;
            return out;
        })
        .join("");
}

function runsToHtml(runs: readonly Run[] | undefined): string {
    if (!runs?.length) return "";
    return runs
        .map(run => {
            if (!("text" in run)) {
                if (run.type === "mention") {
                    const label = typeof run.attrs?.label === "string" && run.attrs.label ? run.attrs.label : "mention";
                    return `<span class="mention">@${escapeHtml(label)}</span>`;
                }
                if (run.type === "binding") {
                    const cached = typeof run.attrs?.cachedValue === "string" && run.attrs.cachedValue ? run.attrs.cachedValue : "";
                    const unitId = typeof run.attrs?.unitId === "string" ? run.attrs.unitId : "";
                    const ref = typeof run.attrs?.ref === "string" ? run.attrs.ref : "A1";
                    const label = cached || (unitId ? `{{${unitId}!${ref}}}` : `{{${ref}}}`);
                    return `<span class="binding">${escapeHtml(label)}</span>`;
                }
                if (run.type === "footnote") {
                    const note = typeof run.attrs?.content === "string" ? run.attrs.content : "";
                    return note ? `<sup class="footnote">[${escapeHtml(note)}]</sup>` : "";
                }
                return "";
            }
            const m = run.marks ?? {};
            if (m.suggestion === "delete") return "";
            let out = escapeHtml(run.text);
            if (m.code) out = `<code>${out}</code>`;
            if (m.bold) out = `<strong>${out}</strong>`;
            if (m.italic) out = `<em>${out}</em>`;
            if (m.underline) out = `<u>${out}</u>`;
            if (m.strike) out = `<s>${out}</s>`;
            if (m.superscript) out = `<sup>${out}</sup>`;
            if (m.subscript) out = `<sub>${out}</sub>`;
            const styles: string[] = [];
            if (typeof m.color === "string" && m.color) styles.push(`color:${escapeHtml(m.color)}`);
            if (typeof m.highlight === "string" && m.highlight) styles.push(`background:${escapeHtml(m.highlight)}`);
            if (typeof m.fontFamily === "string" && m.fontFamily) styles.push(`font-family:${escapeHtml(m.fontFamily)}`);
            if (typeof m.fontSize === "number" && m.fontSize !== 15) styles.push(`font-size:${m.fontSize}px`);
            if (styles.length) out = `<span style="${styles.join(";")}">${out}</span>`;
            if (typeof m.link === "string" && m.link) {
                out = `<a href="${escapeHtml(m.link)}" target="_blank" rel="noreferrer">${out}</a>`;
            }
            return out;
        })
        .join("");
}

/**
 * Serializes a DocOffice CRDT document model cleanly to Markdown.
 */
export function documentToMarkdown(model: NodeJSON): string {
    const lines: string[] = [];
    for (const node of model.children ?? []) {
        switch (node.type) {
            case "heading1":
                lines.push(`# ${runsToMarkdown(node.runs)}`);
                break;
            case "heading2":
                lines.push(`## ${runsToMarkdown(node.runs)}`);
                break;
            case "heading3":
                lines.push(`### ${runsToMarkdown(node.runs)}`);
                break;
            case "quote":
                lines.push(`> ${runsToMarkdown(node.runs)}`);
                break;
            case "code-block": {
                const lang = typeof node.attrs?.language === "string" ? node.attrs.language : "";
                lines.push(`\`\`\`${lang}\n${extractNodeText(node)}\n\`\`\``);
                break;
            }
            case "task":
                lines.push(`- [${node.attrs?.checked ? "x" : " "}] ${runsToMarkdown(node.runs)}`);
                break;
            case "list": {
                const numbered = node.children?.[0]?.attrs?.listType === "numbered";
                const items = (node.children ?? []).map(
                    (item, idx) => `${numbered ? `${idx + 1}.` : "-"} ${runsToMarkdown(item.runs)}`,
                );
                lines.push(items.join("\n"));
                break;
            }
            case "callout":
                lines.push(`> [!NOTE]\n> ${extractNodeText(node)}`);
                break;
            case "divider":
                lines.push("---");
                break;
            case "page-break":
                lines.push("\n<!-- page-break -->\n");
                break;
            case "equation":
                lines.push(`$$\n${typeof node.attrs?.latex === "string" ? node.attrs.latex : ""}\n$$`);
                break;
            case "toc":
                lines.push("[TOC]");
                break;
            case "toggle": {
                const title = typeof node.attrs?.title === "string" ? node.attrs.title : "Toggle";
                lines.push(`<details><summary>${title}</summary>\n\n${extractNodeText(node)}\n\n</details>`);
                break;
            }
            case "figure": {
                const imgBlock = node.children?.[0];
                const imgRun = imgBlock?.runs?.find(r => "type" in r && r.type === "inline-image");
                const src = imgRun && "attrs" in imgRun && typeof imgRun.attrs?.src === "string" ? imgRun.attrs.src : "";
                const alt = imgRun && "attrs" in imgRun && typeof imgRun.attrs?.alt === "string" ? imgRun.attrs.alt : "image";
                const caption = node.children?.[1] ? extractNodeText(node.children[1]) : "";
                lines.push(`![${alt}](${src})${caption ? `\n*${caption}*` : ""}`);
                break;
            }
            case "table": {
                const rows = node.children ?? [];
                const mdRows: string[] = [];
                rows.forEach((row, rIdx) => {
                    const cells = (row.children ?? []).map(cell => {
                        const para = cell.children?.[0]?.children?.[0];
                        return (para ? runsToMarkdown(para.runs) : "").replace(/\|/g, "\\|");
                    });
                    mdRows.push(`| ${cells.join(" | ")} |`);
                    if (rIdx === 0) {
                        mdRows.push(`| ${cells.map(() => "---").join(" | ")} |`);
                    }
                });
                lines.push(mdRows.join("\n"));
                break;
            }
            case "columns":
            case "column": {
                const nested = documentToMarkdown({type: "doc", children: node.children ?? []});
                if (nested) lines.push(nested);
                break;
            }
            case "embed": {
                const title = typeof node.attrs?.title === "string" && node.attrs.title ? node.attrs.title : "";
                const ref =
                    (typeof node.attrs?.unitId === "string" && node.attrs.unitId) ||
                    (typeof node.attrs?.targetUnitId === "string" && node.attrs.targetUnitId) ||
                    (typeof node.attrs?.src === "string" && node.attrs.src) ||
                    "embed";
                lines.push(title ? `[${title}](${ref})` : `[Embed: ${ref}]`);
                break;
            }
            default:
                lines.push(runsToMarkdown(node.runs));
                break;
        }
    }
    return lines.join("\n\n");
}

/**
 * Serializes a DocOffice CRDT document model cleanly to standalone printable HTML.
 */
export function documentToHtml(model: NodeJSON, title = "Document"): string {
    const bodyParts: string[] = [];
    for (const node of model.children ?? []) {
        switch (node.type) {
            case "heading1":
                bodyParts.push(`<h1>${runsToHtml(node.runs)}</h1>`);
                break;
            case "heading2":
                bodyParts.push(`<h2>${runsToHtml(node.runs)}</h2>`);
                break;
            case "heading3":
                bodyParts.push(`<h3>${runsToHtml(node.runs)}</h3>`);
                break;
            case "quote":
                bodyParts.push(`<blockquote>${runsToHtml(node.runs)}</blockquote>`);
                break;
            case "code-block":
                bodyParts.push(`<pre><code>${escapeHtml(extractNodeText(node))}</code></pre>`);
                break;
            case "task":
                bodyParts.push(`<p>${node.attrs?.checked ? "☑" : "☐"} ${runsToHtml(node.runs)}</p>`);
                break;
            case "list": {
                const tag = node.children?.[0]?.attrs?.listType === "numbered" ? "ol" : "ul";
                const lis = (node.children ?? []).map(item => `<li>${runsToHtml(item.runs)}</li>`).join("");
                bodyParts.push(`<${tag}>${lis}</${tag}>`);
                break;
            }
            case "callout":
                bodyParts.push(`<div class="callout">${escapeHtml(extractNodeText(node))}</div>`);
                break;
            case "divider":
                bodyParts.push("<hr />");
                break;
            case "page-break":
                bodyParts.push('<div style="page-break-after:always"></div>');
                break;
            case "equation":
                bodyParts.push(`<div class="equation"><code>${escapeHtml(typeof node.attrs?.latex === "string" ? node.attrs.latex : "")}</code></div>`);
                break;
            case "toc": {
                const items = extractOutline(model)
                    .map(o => `<li style="margin-left:${(o.level - 1) * 14}px">${escapeHtml(o.text)}</li>`)
                    .join("");
                bodyParts.push(`<nav class="toc"><strong>목차</strong><ul>${items}</ul></nav>`);
                break;
            }
            case "toggle": {
                const title = typeof node.attrs?.title === "string" ? node.attrs.title : "Toggle";
                bodyParts.push(`<details open><summary>${escapeHtml(title)}</summary><p>${escapeHtml(extractNodeText(node))}</p></details>`);
                break;
            }
            case "figure": {
                const imgBlock = node.children?.[0];
                const imgRun = imgBlock?.runs?.find(r => "type" in r && r.type === "inline-image");
                const src = imgRun && "attrs" in imgRun && typeof imgRun.attrs?.src === "string" ? imgRun.attrs.src : "";
                const alt = imgRun && "attrs" in imgRun && typeof imgRun.attrs?.alt === "string" ? imgRun.attrs.alt : "image";
                const caption = node.children?.[1] ? extractNodeText(node.children[1]) : "";
                bodyParts.push(
                    `<figure><img src="${escapeHtml(src)}" alt="${escapeHtml(alt)}" style="max-width:100%" />${caption ? `<figcaption>${escapeHtml(caption)}</figcaption>` : ""}</figure>`,
                );
                break;
            }
            case "table": {
                const trs = (node.children ?? [])
                    .map((row, rIdx) => {
                        const cellTag = rIdx === 0 && node.attrs?.header ? "th" : "td";
                        const tds = (row.children ?? [])
                            .map(cell => {
                                const para = cell.children?.[0]?.children?.[0];
                                return `<${cellTag}>${para ? runsToHtml(para.runs) : ""}</${cellTag}>`;
                            })
                            .join("");
                        return `<tr>${tds}</tr>`;
                    })
                    .join("");
                bodyParts.push(`<table><tbody>${trs}</tbody></table>`);
                break;
            }
            case "columns": {
                const colsHtml = (node.children ?? [])
                    .map(col => `<div class="column">${(col.children ?? []).map(c => `<p>${escapeHtml(extractNodeText(c))}</p>`).join("")}</div>`)
                    .join("");
                bodyParts.push(`<div class="columns" style="display:grid;grid-template-columns:repeat(${Math.max(2, (node.children ?? []).length)},1fr);gap:16px">${colsHtml}</div>`);
                break;
            }
            case "embed": {
                const title = typeof node.attrs?.title === "string" && node.attrs.title ? node.attrs.title : "";
                const ref =
                    (typeof node.attrs?.unitId === "string" && node.attrs.unitId) ||
                    (typeof node.attrs?.targetUnitId === "string" && node.attrs.targetUnitId) ||
                    (typeof node.attrs?.src === "string" && node.attrs.src) ||
                    "embed";
                bodyParts.push(`<div class="embed" data-embed-ref="${escapeHtml(ref)}">${escapeHtml(title || ref)}</div>`);
                break;
            }
            default:
                bodyParts.push(`<p>${runsToHtml(node.runs)}</p>`);
                break;
        }
    }
    return `<!doctype html><html lang="ko"><head><meta charset="utf-8"><title>${escapeHtml(title)}</title><style>body{max-width:760px;margin:40px auto;font-family:system-ui,sans-serif;line-height:1.7;color:#0f172a}table{width:100%;border-collapse:collapse}th,td{border:1px solid #cbd5e1;padding:8px}.callout{background:#eff6ff;border-left:4px solid #2563eb;padding:12px 16px;border-radius:6px}</style></head><body>${bodyParts.join("\n")}</body></html>`;
}

/**
 * Parses Markdown text into OFFICE_DOC_SCHEMA-compatible NodeJSON blocks for direct CRDT import.
 */
export function markdownToDocumentNodes(markdown: string): NodeJSON[] {
    const lines = markdown.replace(/\r\n/g, "\n").split("\n");
    const nodes: NodeJSON[] = [];
    let i = 0;

    while (i < lines.length) {
        const raw = lines[i];
        const trimmed = raw.trim();

        if (!trimmed) {
            i++;
            continue;
        }
        if (trimmed.startsWith("```")) {
            const lang = trimmed.slice(3).trim() || "text";
            const codeLines: string[] = [];
            i++;
            while (i < lines.length && !lines[i].trim().startsWith("```")) {
                codeLines.push(lines[i]);
                i++;
            }
            i++;
            nodes.push({
                type: "code-block",
                attrs: {language: lang},
                runs: codeLines.length ? [{text: codeLines.join("\n"), marks: {}}] : [],
            });
            continue;
        }
        if (trimmed.startsWith("$$")) {
            const eqLines: string[] = [];
            const inlineEq = trimmed.slice(2).replace(/\$\$$/, "").trim();
            if (inlineEq && trimmed.endsWith("$$") && trimmed.length > 4) {
                nodes.push({type: "equation", attrs: {latex: inlineEq}});
                i++;
                continue;
            }
            i++;
            while (i < lines.length && !lines[i].trim().startsWith("$$")) {
                eqLines.push(lines[i]);
                i++;
            }
            i++;
            nodes.push({type: "equation", attrs: {latex: eqLines.join("\n").trim() || "E = mc^2"}});
            continue;
        }
        if (trimmed === "---" || trimmed === "***") {
            nodes.push({type: "divider"});
            i++;
            continue;
        }
        if (trimmed === "<!-- page-break -->") {
            nodes.push({type: "page-break"});
            i++;
            continue;
        }
        if (trimmed.startsWith("### ")) {
            nodes.push({type: "heading3", runs: [{text: trimmed.slice(4), marks: {}}]});
            i++;
            continue;
        }
        if (trimmed.startsWith("## ")) {
            nodes.push({type: "heading2", runs: [{text: trimmed.slice(3), marks: {}}]});
            i++;
            continue;
        }
        if (trimmed.startsWith("# ")) {
            nodes.push({type: "heading1", runs: [{text: trimmed.slice(2), marks: {}}]});
            i++;
            continue;
        }
        if (trimmed.startsWith("> ")) {
            nodes.push({type: "quote", runs: [{text: trimmed.slice(2), marks: {}}]});
            i++;
            continue;
        }
        const taskMatch = /^-\s+\[([ xX])\]\s+(.*)$/.exec(trimmed);
        if (taskMatch) {
            nodes.push({
                type: "task",
                attrs: {checked: taskMatch[1].toLowerCase() === "x"},
                runs: [{text: taskMatch[2], marks: {}}],
            });
            i++;
            continue;
        }
        const bulletMatch = /^[-*]\s+(.*)$/.exec(trimmed);
        if (bulletMatch) {
            nodes.push({
                type: "list-item",
                attrs: {listType: "bullet", level: 0},
                runs: [{text: bulletMatch[1], marks: {}}],
            });
            i++;
            continue;
        }
        const numMatch = /^\d+\.\s+(.*)$/.exec(trimmed);
        if (numMatch) {
            nodes.push({
                type: "list-item",
                attrs: {listType: "numbered", level: 0},
                runs: [{text: numMatch[1], marks: {}}],
            });
            i++;
            continue;
        }
        nodes.push({type: "paragraph", runs: [{text: trimmed, marks: {}}]});
        i++;
    }

    return nodes.length ? nodes : [{type: "paragraph", runs: []}];
}
