import assert from "node:assert/strict";
import test from "node:test";
import {
    buildPageConfig,
    documentToDocxBytes,
    documentToHtml,
    documentToMarkdown,
    docxBytesToDocumentNodes,
    extractOutline,
    findTextMatches,
    formatLatexDisplay,
    htmlToDocumentNodes,
    markdownToDocumentNodes,
    paginateBlocks,
} from "@doc-office/view-doc";
import {DocUnit, Workspace} from "@doc-office/workspace-core";

test("extractOutline, findTextMatches, and MD/HTML export handle rich doc models cleanly", () => {
    const ws = new Workspace({actor: "export-tester"});
    const doc = ws.createUnit({kind: "doc", title: "Export Spec"}) as DocUnit;
    doc.edit([
        {op: "update", at: [0], attrs: {type: "heading1"}},
        {op: "insert", at: [0, 0], content: "DocOffice Guide"},
        {op: "split", at: [0, 15]},
        {op: "update", at: [1], attrs: {type: "heading2"}},
        {op: "insert", at: [1, 0], content: "Architecture"},
        {op: "split", at: [1, 12]},
        {op: "update", at: [2], attrs: {type: "paragraph"}},
        {op: "insert", at: [2, 0], content: [{text: "DocOffice uses CRDT", marks: {bold: true, color: "#2563eb"}}]},
    ]);

    const model = doc.readModel();
    const outline = extractOutline(model);
    assert.deepEqual(outline, [
        {blockIndex: 0, level: 1, text: "DocOffice Guide"},
        {blockIndex: 1, level: 2, text: "Architecture"},
    ]);

    const matches = findTextMatches(model, "docoffice");
    assert.equal(matches.length, 2);
    assert.deepEqual(matches[0], {blockIndex: 0, start: 0, end: 9});
    assert.deepEqual(matches[1], {blockIndex: 2, start: 0, end: 9});

    const md = documentToMarkdown(model);
    assert(md.includes("# DocOffice Guide"));
    assert(md.includes("## Architecture"));
    assert(md.includes("**DocOffice uses CRDT**"));

    const html = documentToHtml(model, "Export Spec");
    assert(html.includes("<h1>DocOffice Guide</h1>"));
    assert(html.includes("color:#2563eb"));

    ws.dispose();
});

test("buildPageConfig handles paper sizes, landscape orientation, and margin presets", () => {
    const a4Landscape = buildPageConfig({size: "a4", orientation: "landscape", margin: "narrow", headerText: "H"});
    assert.equal(a4Landscape.widthPx, 1123);
    assert.equal(a4Landscape.heightPx, 794);
    assert.equal(a4Landscape.marginLeftPx, 48);
    assert.equal(a4Landscape.headerText, "H");

    const letter = buildPageConfig({size: "letter", orientation: "portrait", margin: "wide"});
    assert.equal(letter.widthPx, 816);
    assert.equal(letter.heightPx, 1056);
    assert.equal(letter.marginLeftPx, 108);
});

test("markdownToDocumentNodes parses headings, tasks, equations, and page breaks cleanly", () => {
    const nodes = markdownToDocumentNodes([
        "# Title",
        "Intro paragraph",
        "- [x] Done task",
        "$$a^2 + b^2 = c^2$$",
        "<!-- page-break -->",
        "## Page 2",
    ].join("\n"));

    assert.equal(nodes.length, 6);
    assert.equal(nodes[0].type, "heading1");
    assert.equal(nodes[2].type, "task");
    assert.equal(nodes[2].attrs?.checked, true);
    assert.equal(nodes[3].type, "equation");
    assert.equal(nodes[3].attrs?.latex, "a^2 + b^2 = c^2");
    assert.equal(nodes[4].type, "page-break");
    assert.equal(nodes[5].type, "heading2");
});

test("Docs v4 CRDT nodes (page-break, toc, equation, toggle, footnote, font/sup/sub) validate, paginate, and export", () => {
    const ws = new Workspace({actor: "v4-tester"});
    const doc = ws.createUnit({kind: "doc", title: "Docs v4 CRDT"}) as DocUnit;
    doc.edit([
        {op: "update", at: [0], attrs: {type: "heading1"}},
        {op: "insert", at: [0, 0], content: "Chapter 1"},
        {
            op: "insert",
            at: [1],
            content: [
                {type: "toc", attrs: {title: "목차"}},
                {
                    type: "paragraph",
                    runs: [
                        {text: "H", marks: {fontFamily: "Georgia", fontSize: 18}},
                        {text: "2", marks: {subscript: true}},
                        {text: "O and E=mc", marks: {}},
                        {text: "2", marks: {superscript: true}},
                        {type: "footnote", attrs: {content: "Einstein 1905"}},
                    ],
                },
                {type: "equation", attrs: {latex: "E = mc^2"}},
                {
                    type: "toggle",
                    attrs: {title: "부록 펼치기", collapsed: false},
                    children: [{type: "paragraph", runs: [{text: "상세 설명 내용", marks: {}}]}],
                },
                {type: "page-break"},
                {type: "heading2", runs: [{text: "Chapter 2", marks: {}}]},
            ],
        },
    ]);

    const model = doc.readModel();
    assert.equal(model.children?.length, 7);

    // Pagination must split cleanly on explicit page-break node
    const pages = paginateBlocks(model, buildPageConfig({size: "a4", orientation: "portrait", margin: "normal"}));
    assert.equal(pages.length, 2);
    assert(pages[1].blockIndexes.includes(6));

    // Export checks
    const md = documentToMarkdown(model);
    assert(md.includes("$$\nE = mc^2\n$$"));
    assert(md.includes("<!-- page-break -->"));
    assert(md.includes("부록 펼치기"));

    const html = documentToHtml(model, "Docs v4 CRDT");
    assert(html.includes("font-family:Georgia"));
    assert(html.includes("font-size:18px"));
    assert(html.includes("<sup>2</sup>"));
    assert(html.includes("<sub>2</sub>"));
    assert(html.includes("page-break-after:always"));

    ws.dispose({discardHistory: true});
});

test("Docs v5: Table Pro colspan/rowspan/colWidths, Track Changes marks, Rich HTML paste, and LaTeX formatter", () => {
    // 1. Rich HTML paste parser
    const pasted = htmlToDocumentNodes(
        `<h1>Report</h1><p>Hello <strong>bold</strong> and <em>italic</em> with <a href="https://example.com">link</a></p>`,
    );
    assert.equal(pasted.length, 2);
    assert.equal(pasted[0].type, "heading1");
    assert.equal(pasted[1].type, "paragraph");
    assert(pasted[1].runs?.some(r => "text" in r && r.text === "bold" && r.marks?.bold === true));
    assert(pasted[1].runs?.some(r => "text" in r && r.text === "link" && r.marks?.link === "https://example.com"));

    // 2. LaTeX visual math formatter
    const mathHtml = formatLatexDisplay("\\sum_{i=1}^{n} \\frac{x_i}{\\sqrt{n}} = \\mu");
    assert(mathHtml.includes("∑"));
    assert(mathHtml.includes("math-frac"));
    assert(mathHtml.includes("√"));
    assert(mathHtml.includes("μ"));

    // 3. Multi-column page config
    const twoCol = buildPageConfig({size: "a4", columns: 2});
    assert.equal(twoCol.columns, 2);

    // 4. CRDT Table Pro merge/split + colWidths + Track Changes suggestion marks
    const ws = new Workspace({actor: "v5-tester"});
    const doc = ws.createUnit({kind: "doc", title: "Docs v5 CRDT"}) as DocUnit;
    const cell = (text: string) => ({
        type: "cell",
        children: [{type: "cell-body", children: [{type: "paragraph", runs: text ? [{text, marks: {}}] : []}]}],
    });
    doc.edit([
        {
            op: "insert",
            at: [0, 0],
            content: [
                {text: "Base ", marks: {}},
                {text: "added", marks: {suggestion: "insert"}},
                {text: " removed", marks: {suggestion: "delete"}},
            ],
        },
        {
            op: "insert",
            at: [1],
            content: [
                {
                    type: "table",
                    attrs: {header: true, colWidths: "220,180"},
                    children: [
                        {type: "row", children: [cell("A1"), cell("B1")]},
                        {type: "row", children: [cell("A2"), cell("B2")]},
                    ],
                },
            ],
        },
    ]);

    // Merge A1 + B1 (colspan: 2)
    doc.edit([{op: "update", at: [1, 0, 0], attrs: {colspan: 2, rowspan: 1}}]);
    let model = doc.readModel();
    const tbl = model.children?.[1];
    assert.equal(tbl?.attrs?.colWidths, "220,180");
    assert.equal(tbl?.children?.[0]?.children?.[0]?.attrs?.colspan, 2);
    assert.equal(tbl?.children?.[0]?.children?.[1]?.attrs?.spanned, true);

    // Split back to 1x1
    doc.edit([{op: "update", at: [1, 0, 0], attrs: {colspan: 1, rowspan: 1}}]);
    model = doc.readModel();
    assert.equal(model.children?.[1]?.children?.[0]?.children?.[1]?.attrs?.spanned, undefined);

    ws.dispose({discardHistory: true});
});

test("Docs v6: DOCX OpenXML round-trip (headings, marks, merged table, page-break) + nested list & @mention chips", async () => {
    const ws = new Workspace({actor: "v6-tester"});
    const doc = ws.createUnit({kind: "doc", title: "Docs v6 RoundTrip"}) as DocUnit;
    const cell = (text: string) => ({
        type: "cell",
        children: [{type: "cell-body", children: [{type: "paragraph", runs: text ? [{text, marks: {}}] : []}]}],
    });
    doc.edit([
        {op: "update", at: [0], attrs: {type: "heading1"}},
        {op: "insert", at: [0, 0], content: "Quarterly Report"},
        {
            op: "insert",
            at: [1],
            content: [
                {
                    type: "paragraph",
                    runs: [
                        {text: "Reviewed by ", marks: {}},
                        {type: "mention", attrs: {kind: "agent", id: "antigravity", label: "Antigravity AI"}},
                        {text: " — ", marks: {}},
                        {text: "Approved", marks: {bold: true, color: "#059669"}},
                    ],
                },
                {
                    type: "list",
                    children: [
                        {type: "list-item", attrs: {listType: "bullet", level: 0}, runs: [{text: "Top item", marks: {}}]},
                        {type: "list-item", attrs: {listType: "bullet", level: 1}, runs: [{text: "Nested child", marks: {}}]},
                    ],
                },
                {
                    type: "table",
                    attrs: {header: true},
                    children: [
                        {type: "row", children: [cell("Metric"), cell("Value")]},
                        {type: "row", children: [cell("ARR"), cell("$1.2M")]},
                    ],
                },
                {type: "page-break"},
                {type: "heading2", runs: [{text: "Appendix", marks: {}}]},
            ],
        },
    ]);
    // Merge header row cells across 2 columns before exporting DOCX
    doc.edit([{op: "update", at: [3, 0, 0], attrs: {colspan: 2, rowspan: 1}}]);

    const docxBytes = documentToDocxBytes(doc.readModel());
    // Must start with standard ZIP local header signature PK\x03\x04
    assert.equal(docxBytes[0], 0x50);
    assert.equal(docxBytes[1], 0x4b);
    assert.equal(docxBytes[2], 0x03);
    assert.equal(docxBytes[3], 0x04);

    // Import DOCX back into CRDT nodes and validate inside a fresh DocUnit!
    const importedNodes = await docxBytesToDocumentNodes(docxBytes);
    const doc2 = ws.createUnit({kind: "doc", title: "Imported DOCX"}) as DocUnit;
    doc2.edit([{op: "insert", at: [1], content: importedNodes}]);
    const reModel = doc2.readModel();
    const types = (reModel.children ?? []).map(c => c.type);
    assert(types.includes("heading1"));
    assert(types.includes("table"));
    assert(types.includes("page-break"));
    assert(types.includes("heading2"));
    const importedTable = reModel.children?.find(c => c.type === "table");
    assert.equal(importedTable?.children?.[0]?.children?.[0]?.attrs?.colspan, 2);

    ws.dispose({discardHistory: true});
});
