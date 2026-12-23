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
                if (run.type === "link") {
                    const inner = runsToMarkdown((run as unknown as {runs?: readonly Run[]}).runs);
                    const url =
                        typeof run.attrs?.url === "string" && run.attrs.url
                            ? run.attrs.url
                            : typeof run.attrs?.href === "string" && run.attrs.href
                              ? run.attrs.href
                              : "";
                    return url ? `[${inner}](${url})` : inner;
                }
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
                if (run.type === "link") {
                    const inner = runsToHtml((run as unknown as {runs?: readonly Run[]}).runs);
                    const url =
                        typeof run.attrs?.url === "string" && run.attrs.url
                            ? run.attrs.url
                            : typeof run.attrs?.href === "string" && run.attrs.href
                              ? run.attrs.href
                              : "";
                    return url ? `<a href="${escapeHtml(url)}" target="_blank" rel="noreferrer">${inner}</a>` : inner;
                }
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

function parseInlineMarkdownRuns(rawText: string, allowLinkMark: boolean): Run[] {
    if (!rawText) return [];
    const tokenRe =
        /(\[([^\]]+)\]\((https?:\/\/[^\s)]+)\)|`([^`]+)`|\*\*\*([^*]+)\*\*\*|\*\*([^*]+)\*\*|\*([^*]+)\*|~~([^~]+)~~)/g;
    const runs: Run[] = [];
    let lastIndex = 0;
    let m: RegExpExecArray | null;

    while ((m = tokenRe.exec(rawText)) !== null) {
        if (m.index > lastIndex) {
            runs.push({text: rawText.slice(lastIndex, m.index), marks: {}});
        }
        if (m[2] !== undefined && m[3] !== undefined) {
            const innerRuns = parseInlineMarkdownRuns(m[2], false);
            for (const ir of innerRuns) {
                if ("text" in ir) {
                    runs.push({
                        text: ir.text,
                        marks: allowLinkMark ? {...(ir.marks ?? {}), link: m[3]} : {...(ir.marks ?? {})},
                    });
                }
            }
        } else if (m[4] !== undefined) {
            runs.push({text: m[4], marks: {code: true}});
        } else if (m[5] !== undefined) {
            runs.push({text: m[5], marks: {bold: true, italic: true}});
        } else if (m[6] !== undefined) {
            runs.push({text: m[6], marks: {bold: true}});
        } else if (m[7] !== undefined) {
            runs.push({text: m[7], marks: {italic: true}});
        } else if (m[8] !== undefined) {
            runs.push({text: m[8], marks: {strike: true}});
        }
        lastIndex = m.index + m[0].length;
    }

    if (lastIndex < rawText.length) {
        runs.push({text: rawText.slice(lastIndex), marks: {}});
    }
    return runs.length ? runs : [{text: rawText, marks: {}}];
}

function splitMarkdownTableRow(line: string): string[] {
    let body = line.trim();
    if (body.startsWith("|")) body = body.slice(1);
    if (body.endsWith("|") && !body.endsWith("\\|")) body = body.slice(0, -1);
    const cells: string[] = [];
    let cur = "";
    for (let i = 0; i < body.length; i++) {
        if (body[i] === "\\" && body[i + 1] === "|") {
            cur += "|";
            i++;
        } else if (body[i] === "|") {
            cells.push(cur.trim());
            cur = "";
        } else {
            cur += body[i];
        }
    }
    cells.push(cur.trim());
    return cells;
}

const GFM_TABLE_SEP_RE = /^\|?\s*:?-{2,}:?(?:\s*\|\s*:?-{2,}:?)+\s*\|?$/;

/**
 * Parses Markdown text into OFFICE_DOC_SCHEMA-compatible NodeJSON blocks for direct CRDT import.
 * Supports headings, inline marks, grouped bullet/numbered lists, tasks, GFM tables, callouts,
 * `<details>` toggles, `[TOC]`, figures (`![alt](src)`), equations, dividers, and page-breaks.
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
        if (trimmed === "[TOC]") {
            nodes.push({type: "toc", attrs: {title: "목차"}});
            i++;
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

        // Toggle block: <details><summary>Title</summary> ... </details>
        const toggleStart = /^<details\b[^>]*>\s*<summary>([\s\S]*?)<\/summary>\s*(.*)$/i.exec(trimmed);
        if (toggleStart) {
            const title = toggleStart[1].trim() || "Toggle";
            const collapsed = !/^<details\b[^>]*\bopen\b/i.test(trimmed);
            const restSameLine = toggleStart[2].trim();
            const bodyLines: string[] = [];
            if (restSameLine.endsWith("</details>")) {
                const inlineBody = restSameLine.replace(/<\/details>\s*$/i, "").trim();
                if (inlineBody) bodyLines.push(inlineBody);
                i++;
            } else {
                if (restSameLine) bodyLines.push(restSameLine);
                i++;
                while (i < lines.length && !/<\/details>\s*$/i.test(lines[i].trim())) {
                    bodyLines.push(lines[i]);
                    i++;
                }
                if (i < lines.length) {
                    const beforeClose = lines[i].trim().replace(/<\/details>\s*$/i, "").trim();
                    if (beforeClose) bodyLines.push(beforeClose);
                    i++;
                }
            }
            const allowedToggleChildren = new Set(["paragraph", "list", "code-block", "task", "table"]);
            const parsedInner = bodyLines.join("\n").trim()
                ? markdownToDocumentNodes(bodyLines.join("\n")).map(child =>
                      allowedToggleChildren.has(child.type)
                          ? child
                          : {type: "paragraph", runs: parseInlineMarkdownRuns(extractNodeText(child), true)},
                  )
                : [{type: "paragraph", runs: []}];
            nodes.push({
                type: "toggle",
                attrs: {title, collapsed},
                children: parsedInner.length > 0 ? parsedInner : [{type: "paragraph", runs: []}],
            });
            continue;
        }

        // GitHub-flavored Callout: > [!NOTE] / > [!WARNING] / > [!TIP] / > [!IMPORTANT]
        const calloutStart = /^>\s*\[!(NOTE|INFO|WARNING|WARN|SUCCESS|TIP|AI|IMPORTANT)\]\s*(.*)$/i.exec(trimmed);
        if (calloutStart) {
            const kindUpper = calloutStart[1].toUpperCase();
            const tone: "info" | "warning" | "success" | "ai" =
                kindUpper === "WARNING" || kindUpper === "WARN"
                    ? "warning"
                    : kindUpper === "SUCCESS" || kindUpper === "TIP"
                      ? "success"
                      : kindUpper === "AI" || kindUpper === "IMPORTANT"
                        ? "ai"
                        : "info";
            const calloutParagraphs: string[] = [];
            if (calloutStart[2].trim()) calloutParagraphs.push(calloutStart[2].trim());
            i++;
            while (i < lines.length && /^>\s?/.test(lines[i].trim())) {
                const lineBody = lines[i].trim().replace(/^>\s?/, "").trim();
                if (lineBody) calloutParagraphs.push(lineBody);
                i++;
            }
            nodes.push({
                type: "callout",
                attrs: {tone, icon: "sparkle"},
                children:
                    calloutParagraphs.length > 0
                        ? calloutParagraphs.map(p => ({type: "paragraph", runs: parseInlineMarkdownRuns(p, true)}))
                        : [{type: "paragraph", runs: []}],
            });
            continue;
        }

        // GFM Markdown Table: | Header 1 | Header 2 | \n | --- | --- |
        if (trimmed.includes("|") && i + 1 < lines.length && GFM_TABLE_SEP_RE.test(lines[i + 1].trim())) {
            const headerCells = splitMarkdownTableRow(trimmed);
            const rawRows: string[][] = [headerCells];
            i += 2; // skip header + separator
            while (i < lines.length) {
                const rowLine = lines[i].trim();
                if (!rowLine || !rowLine.includes("|") || GFM_TABLE_SEP_RE.test(rowLine)) break;
                rawRows.push(splitMarkdownTableRow(rowLine));
                i++;
            }
            const colCount = Math.max(1, ...rawRows.map(r => r.length));
            nodes.push({
                type: "table",
                attrs: {header: true},
                children: rawRows.map((rowCells, rIdx) => ({
                    type: "row",
                    children: Array.from({length: colCount}, (_, cIdx) => {
                        const cellText = rowCells[cIdx] ?? "";
                        const parsedRuns = parseInlineMarkdownRuns(cellText, true).map(run =>
                            rIdx === 0 && "text" in run ? {...run, marks: {...(run.marks ?? {}), bold: true}} : run,
                        );
                        return {
                            type: "cell",
                            children: [
                                {
                                    type: "cell-body",
                                    children: [{type: "paragraph", runs: cellText ? parsedRuns : []}],
                                },
                            ],
                        };
                    }),
                })),
            });
            continue;
        }

        // Image / Figure: ![alt](src) (+ optional *caption* on next line)
        const figMatch = /^!\[([^\]]*)\]\(([^)]+)\)$/.exec(trimmed);
        if (figMatch) {
            const alt = figMatch[1].trim() || "image";
            const src = figMatch[2].trim();
            i++;
            let caption = "";
            if (i < lines.length) {
                const capMatch = /^\*([^*]+)\*$/.exec(lines[i].trim());
                if (capMatch) {
                    caption = capMatch[1].trim();
                    i++;
                }
            }
            nodes.push({
                type: "figure",
                attrs: {alt},
                children: [
                    {
                        type: "image-block",
                        runs: [{type: "inline-image", attrs: {src, alt, width: 480, height: 270}}],
                    },
                    ...(caption ? [{type: "caption", runs: [{text: caption, marks: {}}]}] : []),
                ],
            });
            continue;
        }

        if (trimmed.startsWith("### ")) {
            nodes.push({type: "heading3", runs: parseInlineMarkdownRuns(trimmed.slice(4), false)});
            i++;
            continue;
        }
        if (trimmed.startsWith("## ")) {
            nodes.push({type: "heading2", runs: parseInlineMarkdownRuns(trimmed.slice(3), false)});
            i++;
            continue;
        }
        if (trimmed.startsWith("# ")) {
            nodes.push({type: "heading1", runs: parseInlineMarkdownRuns(trimmed.slice(2), false)});
            i++;
            continue;
        }
        if (trimmed.startsWith("> ")) {
            nodes.push({type: "quote", runs: parseInlineMarkdownRuns(trimmed.slice(2), false)});
            i++;
            continue;
        }
        const taskMatch = /^-\s+\[([ xX])\]\s+(.*)$/.exec(trimmed);
        if (taskMatch) {
            nodes.push({
                type: "task",
                attrs: {checked: taskMatch[1].toLowerCase() === "x"},
                runs: parseInlineMarkdownRuns(taskMatch[2], false),
            });
            i++;
            continue;
        }

        // Group consecutive bullet items into a valid OFFICE_DOC_SCHEMA `list` block
        if (/^[-*]\s+(?!\[[ xX]\]\s+)/.test(trimmed)) {
            const items: NodeJSON[] = [];
            while (i < lines.length) {
                const rawItem = lines[i];
                const trimItem = rawItem.trim();
                if (/^-\s+\[[ xX]\]\s+/.test(trimItem)) break;
                const bm = /^(\s*)[-*]\s+(.*)$/.exec(rawItem);
                if (!bm) break;
                const level = Math.min(6, Math.floor((bm[1]?.length ?? 0) / 2));
                items.push({
                    type: "list-item",
                    attrs: {listType: "bullet", level},
                    runs: parseInlineMarkdownRuns(bm[2].trim(), false),
                });
                i++;
            }
            if (items.length > 0) {
                nodes.push({type: "list", children: items});
                continue;
            }
        }

        // Group consecutive numbered items into a valid OFFICE_DOC_SCHEMA `list` block
        if (/^\d+\.\s+/.test(trimmed)) {
            const items: NodeJSON[] = [];
            while (i < lines.length) {
                const rawItem = lines[i];
                const nm = /^(\s*)\d+\.\s+(.*)$/.exec(rawItem);
                if (!nm) break;
                const level = Math.min(6, Math.floor((nm[1]?.length ?? 0) / 2));
                items.push({
                    type: "list-item",
                    attrs: {listType: "numbered", level},
                    runs: parseInlineMarkdownRuns(nm[2].trim(), false),
                });
                i++;
            }
            if (items.length > 0) {
                nodes.push({type: "list", children: items});
                continue;
            }
        }

        nodes.push({type: "paragraph", runs: parseInlineMarkdownRuns(trimmed, true)});
        i++;
    }

    return nodes.length ? nodes : [{type: "paragraph", runs: []}];
}
