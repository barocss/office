import type {Marks, NodeJSON, Run} from "@barocss/doc-sync";

function escapeHtml(text: string): string {
    return text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

/**
 * Formats a LaTeX expression into clean visual mathematical HTML without external runtime dependencies.
 * Handles common operators, Greek symbols, fractions, roots, superscripts, subscripts, and \text{}.
 */
export function formatLatexDisplay(latex: string): string {
    let s = escapeHtml(latex.trim());
    if (!s) return "";

    // Innermost-first passes for \text{}, \sqrt{}, and \frac{}{} so nested expressions resolve cleanly
    for (let pass = 0; pass < 4; pass++) {
        s = s.replace(/\\text\{([^{}]+)\}/g, `<span class="math-text">$1</span>`);
        s = s.replace(/\\sqrt\{([^{}]+)\}/g, `<span class="math-sqrt">√<span class="math-rad">$1</span></span>`);
        s = s.replace(
            /\\frac\{([^{}]+)\}\{([^{}]+)\}/g,
            `<span class="math-frac"><span class="math-num">$1</span><span class="math-den">$2</span></span>`,
        );
    }

    // Operators & Greek letters (use (?![a-zA-Z]) because '_' is a word char in regex \b)
    const symbols: Array<[RegExp, string]> = [
        [/\\sum(?![a-zA-Z])/g, `<span class="math-op">∑</span>`],
        [/\\prod(?![a-zA-Z])/g, `<span class="math-op">∏</span>`],
        [/\\int(?![a-zA-Z])/g, `<span class="math-op">∫</span>`],
        [/\\lim(?![a-zA-Z])/g, `<span class="math-fn">lim</span>`],
        [/\\sin(?![a-zA-Z])/g, `<span class="math-fn">sin</span>`],
        [/\\cos(?![a-zA-Z])/g, `<span class="math-fn">cos</span>`],
        [/\\tan(?![a-zA-Z])/g, `<span class="math-fn">tan</span>`],
        [/\\log(?![a-zA-Z])/g, `<span class="math-fn">log</span>`],
        [/\\ln(?![a-zA-Z])/g, `<span class="math-fn">ln</span>`],
        [/\\infty(?![a-zA-Z])/g, "∞"],
        [/\\alpha(?![a-zA-Z])/g, "α"],
        [/\\beta(?![a-zA-Z])/g, "β"],
        [/\\gamma(?![a-zA-Z])/g, "γ"],
        [/\\delta(?![a-zA-Z])/g, "δ"],
        [/\\Delta(?![a-zA-Z])/g, "Δ"],
        [/\\epsilon(?![a-zA-Z])/g, "ε"],
        [/\\theta(?![a-zA-Z])/g, "θ"],
        [/\\lambda(?![a-zA-Z])/g, "λ"],
        [/\\mu(?![a-zA-Z])/g, "μ"],
        [/\\pi(?![a-zA-Z])/g, "π"],
        [/\\sigma(?![a-zA-Z])/g, "σ"],
        [/\\Sigma(?![a-zA-Z])/g, "Σ"],
        [/\\phi(?![a-zA-Z])/g, "φ"],
        [/\\omega(?![a-zA-Z])/g, "ω"],
        [/\\Omega(?![a-zA-Z])/g, "Ω"],
        [/\\pm(?![a-zA-Z])/g, "±"],
        [/\\times(?![a-zA-Z])/g, "×"],
        [/\\cdot(?![a-zA-Z])/g, "·"],
        [/\\div(?![a-zA-Z])/g, "÷"],
        [/\\leq?(?![a-zA-Z])/g, "≤"],
        [/\\geq?(?![a-zA-Z])/g, "≥"],
        [/\\neq?(?![a-zA-Z])/g, "≠"],
        [/\\approx(?![a-zA-Z])/g, "≈"],
        [/\\to(?![a-zA-Z])|\\rightarrow(?![a-zA-Z])/g, "→"],
        [/\\Rightarrow(?![a-zA-Z])/g, "⇒"],
        [/\\in(?![a-zA-Z])/g, "∈"],
        [/\\forall(?![a-zA-Z])/g, "∀"],
        [/\\exists(?![a-zA-Z])/g, "∃"],
        [/\\partial(?![a-zA-Z])/g, "∂"],
        [/\\nabla(?![a-zA-Z])/g, "∇"],
    ];
    for (const [re, sym] of symbols) {
        s = s.replace(re, sym);
    }

    // Superscripts & subscripts: ^{...}, _{...}, ^x, _x
    s = s.replace(/\^\{([^{}]+)\}/g, "<sup>$1</sup>");
    s = s.replace(/_\{([^{}]+)\}/g, "<sub>$1</sub>");
    s = s.replace(/\^([a-zA-Z0-9])/g, "<sup>$1</sup>");
    s = s.replace(/_([a-zA-Z0-9])/g, "<sub>$1</sub>");

    return s;
}

function rgbToHex(raw: string): string {
    const trimmed = raw.trim();
    if (/^#[0-9a-fA-F]{6}$/.test(trimmed)) return trimmed.toLowerCase();
    const m = /^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/.exec(trimmed);
    if (!m) return "";
    const hex = [Number(m[1]), Number(m[2]), Number(m[3])]
        .map(n => Math.max(0, Math.min(255, n)).toString(16).padStart(2, "0"))
        .join("");
    return `#${hex}`;
}

function collectRunsFromDomNode(node: Node, inherited: Marks = {}): Run[] {
    if (node.nodeType === 3) {
        const text = (node.textContent ?? "").replace(/\s+/g, " ");
        if (!text) return [];
        return [{text, marks: {...inherited}}];
    }
    if (node.nodeType !== 1) return [];
    const el = node as HTMLElement;
    const tag = el.tagName.toLowerCase();
    if (tag === "script" || tag === "style" || tag === "meta") return [];
    if (tag === "br") return [{text: " ", marks: {...inherited}}];

    const marks: Marks = {...inherited};
    if (tag === "strong" || tag === "b") marks.bold = true;
    if (tag === "em" || tag === "i") marks.italic = true;
    if (tag === "u") marks.underline = true;
    if (tag === "s" || tag === "del" || tag === "strike") marks.strike = true;
    if (tag === "code") marks.code = true;
    if (tag === "sup") marks.superscript = true;
    if (tag === "sub") marks.subscript = true;
    if (tag === "a") {
        const href = el.getAttribute("href") ?? "";
        if (/^https?:\/\/\S+$/.test(href)) marks.link = href;
    }

    const style = el.style;
    if (style) {
        if (style.fontWeight === "bold" || Number(style.fontWeight) >= 600) marks.bold = true;
        if (style.fontStyle === "italic") marks.italic = true;
        if (style.textDecoration?.includes("underline")) marks.underline = true;
        if (style.textDecoration?.includes("line-through")) marks.strike = true;
        if (style.color) {
            const c = rgbToHex(style.color);
            if (c && c !== "#000000" && c !== "#111827") marks.color = c;
        }
        if (style.backgroundColor && style.backgroundColor !== "transparent") {
            const bg = rgbToHex(style.backgroundColor);
            if (bg && bg !== "#ffffff") marks.highlight = bg;
        }
        if (style.fontSize) {
            const px = Number.parseFloat(style.fontSize);
            if (Number.isFinite(px) && px >= 8 && px <= 96 && Math.round(px) !== 15) {
                marks.fontSize = Math.round(px);
            }
        }
    }

    const runs: Run[] = [];
    for (const child of Array.from(el.childNodes)) {
        runs.push(...collectRunsFromDomNode(child, marks));
    }
    return runs;
}

function makeCell(runs: Run[]): NodeJSON {
    return {
        type: "cell",
        children: [{type: "cell-body", children: [{type: "paragraph", runs}]}],
    };
}

function parseElementToBlocks(el: Element): NodeJSON[] {
    const tag = el.tagName.toLowerCase();
    if (tag === "script" || tag === "style" || tag === "meta" || tag === "head") return [];

    if (tag === "h1") return [{type: "heading1", runs: collectRunsFromDomNode(el)}];
    if (tag === "h2") return [{type: "heading2", runs: collectRunsFromDomNode(el)}];
    if (tag === "h3" || tag === "h4" || tag === "h5" || tag === "h6") {
        return [{type: "heading3", runs: collectRunsFromDomNode(el)}];
    }
    if (tag === "blockquote") return [{type: "quote", runs: collectRunsFromDomNode(el)}];
    if (tag === "pre") {
        const text = (el.textContent ?? "").replace(/\r\n/g, "\n");
        return [{type: "code-block", attrs: {language: "text"}, runs: [{text, marks: {}}]}];
    }
    if (tag === "hr") return [{type: "divider"}];

    if (tag === "ul" || tag === "ol") {
        const listType = tag === "ol" ? "numbered" : "bullet";
        const items: NodeJSON[] = [];
        for (const li of Array.from(el.children)) {
            if (li.tagName.toLowerCase() === "li") {
                items.push({type: "list-item", attrs: {listType, level: 0}, runs: collectRunsFromDomNode(li)});
            }
        }
        if (items.length > 0) return [{type: "list", children: items}];
        return [];
    }

    if (tag === "table") {
        const trEls = Array.from(el.querySelectorAll("tr"));
        const rows: NodeJSON[] = [];
        let maxCols = 0;
        for (const tr of trEls) {
            const cells = Array.from(tr.children).filter(c => {
                const ct = c.tagName.toLowerCase();
                return ct === "td" || ct === "th";
            });
            if (cells.length === 0) continue;
            maxCols = Math.max(maxCols, cells.length);
            rows.push({
                type: "row",
                children: cells.map(c => makeCell(collectRunsFromDomNode(c))),
            });
        }
        if (rows.length > 0 && maxCols > 0) {
            // Normalize row column lengths for valid doc-sync grid
            for (const row of rows) {
                while ((row.children?.length ?? 0) < maxCols) {
                    row.children?.push(makeCell([]));
                }
            }
            return [{type: "table", attrs: {header: true}, children: rows}];
        }
        return [];
    }

    if (tag === "p") {
        const runs = collectRunsFromDomNode(el);
        return runs.length > 0 ? [{type: "paragraph", runs}] : [];
    }

    // Generic container (div, section, article, main, body): recurse if it contains block children
    const blockChildren = Array.from(el.children).filter(c =>
        ["p", "div", "h1", "h2", "h3", "h4", "ul", "ol", "table", "blockquote", "pre", "hr", "section", "article"].includes(
            c.tagName.toLowerCase(),
        ),
    );
    if (blockChildren.length > 0) {
        const out: NodeJSON[] = [];
        for (const child of Array.from(el.children)) {
            out.push(...parseElementToBlocks(child));
        }
        return out;
    }

    const runs = collectRunsFromDomNode(el);
    return runs.length > 0 ? [{type: "paragraph", runs}] : [];
}

/**
 * Pure-JS fallback HTML parser used in non-DOM test environments.
 */
function fallbackHtmlToBlocks(html: string): NodeJSON[] {
    const cleaned = html
        .replace(/<script[\s\S]*?<\/script>/gi, "")
        .replace(/<style[\s\S]*?<\/style>/gi, "")
        .trim();
    const out: NodeJSON[] = [];
    const blockRe = /<(h1|h2|h3|p|blockquote|li|pre)[^>]*>([\s\S]*?)<\/\1>/gi;
    let m: RegExpExecArray | null;
    while ((m = blockRe.exec(cleaned)) !== null) {
        const tag = m[1].toLowerCase();
        const inner = m[2];
        const runs = parseInlineHtmlFallback(inner);
        if (runs.length === 0) continue;
        if (tag === "h1") out.push({type: "heading1", runs});
        else if (tag === "h2") out.push({type: "heading2", runs});
        else if (tag === "h3") out.push({type: "heading3", runs});
        else if (tag === "blockquote") out.push({type: "quote", runs});
        else if (tag === "pre") out.push({type: "code-block", attrs: {language: "text"}, runs});
        else if (tag === "li") out.push({type: "list", children: [{type: "list-item", attrs: {listType: "bullet", level: 0}, runs}]});
        else out.push({type: "paragraph", runs});
    }
    if (out.length === 0) {
        const plain = cleaned.replace(/<[^>]+>/g, " ").replace(/\s+/g, " ").trim();
        if (plain) out.push({type: "paragraph", runs: [{text: plain, marks: {}}]});
    }
    return out;
}

function parseInlineHtmlFallback(html: string): Run[] {
    const runs: Run[] = [];
    const tokenRe = /(<\/?(?:strong|b|em|i|u|s|del|code|sup|sub|a)(?:\s+[^>]*)?>)/gi;
    const parts = html.split(tokenRe);
    const marks: Marks = {};
    for (const part of parts) {
        if (!part) continue;
        const open = /^<(strong|b|em|i|u|s|del|code|sup|sub|a)(?:\s+([^>]*))?>$/i.exec(part);
        if (open) {
            const t = open[1].toLowerCase();
            if (t === "strong" || t === "b") marks.bold = true;
            if (t === "em" || t === "i") marks.italic = true;
            if (t === "u") marks.underline = true;
            if (t === "s" || t === "del") marks.strike = true;
            if (t === "code") marks.code = true;
            if (t === "sup") marks.superscript = true;
            if (t === "sub") marks.subscript = true;
            if (t === "a" && open[2]) {
                const href = /href=["'](https?:\/\/[^"']+)["']/i.exec(open[2]);
                if (href) marks.link = href[1];
            }
            continue;
        }
        const close = /^<\/(strong|b|em|i|u|s|del|code|sup|sub|a)>$/i.exec(part);
        if (close) {
            const t = close[1].toLowerCase();
            if (t === "strong" || t === "b") delete marks.bold;
            if (t === "em" || t === "i") delete marks.italic;
            if (t === "u") delete marks.underline;
            if (t === "s" || t === "del") delete marks.strike;
            if (t === "code") delete marks.code;
            if (t === "sup") delete marks.superscript;
            if (t === "sub") delete marks.subscript;
            if (t === "a") delete marks.link;
            continue;
        }
        const text = part
            .replace(/<[^>]+>/g, "")
            .replace(/&nbsp;/g, " ")
            .replace(/&amp;/g, "&")
            .replace(/&lt;/g, "<")
            .replace(/&gt;/g, ">");
        if (text) runs.push({text, marks: {...marks}});
    }
    return runs;
}

/**
 * Converts Rich HTML clipboard content into valid OFFICE_DOC_SCHEMA CRDT nodes.
 */
export function htmlToDocumentNodes(html: string): NodeJSON[] {
    if (!html.trim()) return [];
    if (typeof DOMParser !== "undefined") {
        const doc = new DOMParser().parseFromString(html, "text/html");
        const nodes: NodeJSON[] = [];
        for (const child of Array.from(doc.body.childNodes)) {
            if (child.nodeType === 1) {
                nodes.push(...parseElementToBlocks(child as Element));
            } else if (child.nodeType === 3) {
                const text = (child.textContent ?? "").trim();
                if (text) nodes.push({type: "paragraph", runs: [{text, marks: {}}]});
            }
        }
        if (nodes.length > 0) return nodes;
    }
    return fallbackHtmlToBlocks(html);
}
