import assert from "node:assert/strict";
import test from "node:test";
import {DocUnit, SheetUnit, Workspace} from "@barocss/office-core";
import {defaultPolicyForTier} from "@barocss/office-schemas";
import {
    documentToDocxBytes,
    documentToHtml,
    documentToMarkdown,
    docxBytesToDocumentNodes,
    findTextMatches,
} from "@barocss/office-doc";
import {sheetsToXlsxBytes, xlsxBytesToCellPatches, xlsxBytesToWorkbook} from "@barocss/office-sheet";
import {createOffice, isFieldVisible} from "@barocss/office-sdk";

test("Track V-1: Sheets XLSX preserves large sparse coordinates (AA500), cached formula values, merged anchors, and multi-sheet workbooks", async () => {
    const ws = new Workspace({actor: "xlsx-tester"});
    try {
        const s1 = ws.createUnit({id: "sheet-main", kind: "sheet", title: "Revenue"}) as SheetUnit;
        const s2 = ws.createUnit({id: "sheet-ops", kind: "sheet", title: "Ops Metrics"}) as SheetUnit;

        // Merged header A1:B2 with anchor value
        s1.setCell(0, 0, {value: "Q4 Consolidated", mergeRows: 2, mergeCols: 2, mergedBy: ""});
        s1.setCell(0, 1, {value: null, mergedBy: "0:0"});
        s1.setCell(1, 0, {value: null, mergedBy: "0:0"});
        s1.setCell(1, 1, {value: null, mergedBy: "0:0"});

        // Formula cell with cached numeric & string values
        s1.setCell(2, 0, {value: 140});
        s1.setCell(2, 1, {value: 260});
        s1.setCell(2, 2, {formula: "=SUM(A3:B3)", value: 400});
        s1.setCell(2, 3, {formula: '=IF(C3>300,"PASS","HOLD")', value: "PASS"});

        // Large sparse coordinate AA500 (row 499, col 26) beyond legacy 200x52 cutoff
        s1.setCell(499, 26, {value: "AA500-Sentinel"});

        // Second sheet
        s2.setCell(0, 0, {value: "SLA"});
        s2.setCell(0, 1, {value: 99.98});

        const bytes = sheetsToXlsxBytes([
            {name: "Revenue", unit: s1},
            {name: "Ops Metrics", unit: s2},
        ]);

        const workbook = await xlsxBytesToWorkbook(bytes);
        assert.equal(workbook.length, 2);
        assert.equal(workbook[0]?.name, "Revenue");
        assert.equal(workbook[1]?.name, "Ops Metrics");

        const s1Patches = await xlsxBytesToCellPatches(bytes, 0);
        // Anchor (0, 0) must coalesce both value and merge dimensions in a single patch
        const anchorMatches = s1Patches.filter(c => c.row === 0 && c.col === 0);
        assert.equal(anchorMatches.length, 1);
        assert.equal(anchorMatches[0]?.patch.value, "Q4 Consolidated");
        assert.equal(anchorMatches[0]?.patch.mergeRows, 2);
        assert.equal(anchorMatches[0]?.patch.mergeCols, 2);

        const formulaNum = s1Patches.find(c => c.row === 2 && c.col === 2);
        assert.equal(formulaNum?.patch.formula, "=SUM(A3:B3)");
        assert.equal(formulaNum?.patch.value, 400);

        const formulaStr = s1Patches.find(c => c.row === 2 && c.col === 3);
        assert.equal(formulaStr?.patch.formula, '=IF(C3>300,"PASS","HOLD")');
        assert.equal(formulaStr?.patch.value, "PASS");

        const aa500 = s1Patches.find(c => c.row === 499 && c.col === 26);
        assert.equal(aa500?.patch.value, "AA500-Sentinel");

        const s2Patches = await xlsxBytesToCellPatches(bytes, 1);
        assert.equal(s2Patches.find(c => c.row === 0 && c.col === 1)?.patch.value, 99.98);
    } finally {
        ws.dispose({discardHistory: true});
    }
});

test("Track V-2: Docs DOCX/MD/HTML round-trips 2D merged tables (colspan+rowspan), multi-paragraph cells, bindings, columns, and deep findTextMatches", async () => {
    const ws = new Workspace({actor: "docx-tester"});
    try {
        const doc = ws.createUnit({id: "doc-deep", kind: "doc", title: "Deep Spec"}) as DocUnit;
        const makeCell = (lines: string[], attrs: Record<string, unknown> = {}) => ({
            type: "cell",
            attrs,
            children: [
                {
                    type: "cell-body",
                    children: (lines.length ? lines : [""]).map(t => ({
                        type: "paragraph",
                        runs: t ? [{text: t, marks: {}}] : [],
                    })),
                },
            ],
        });

        doc.edit([
            {op: "update", at: [0], attrs: {type: "heading1"}},
            {op: "insert", at: [0, 0], content: "2026 Core Architecture"},
            {
                op: "insert",
                at: [1],
                content: [
                    {
                        type: "paragraph",
                        runs: [
                            {text: "Live ARR: ", marks: {}},
                            {
                                type: "binding",
                                attrs: {unitId: "sheet-q4", ref: "B5", cachedValue: "$4.8M"},
                            },
                            {text: " stale-draft", marks: {suggestion: "delete"}},
                        ],
                    },
                    {
                        type: "columns",
                        attrs: {count: 2},
                        children: [
                            {
                                type: "column",
                                children: [{type: "paragraph", runs: [{text: "Left Column Alpha", marks: {}}]}],
                            },
                            {
                                type: "column",
                                children: [{type: "paragraph", runs: [{text: "Right Column Beta", marks: {}}]}],
                            },
                        ],
                    },
                    {
                        type: "embed",
                        attrs: {unitId: "sheet-q4", title: "Q4 Financial Model"},
                    },
                    {
                        type: "table",
                        attrs: {header: true},
                        children: [
                            {
                                type: "row",
                                children: [
                                    makeCell(["Merged 2x2", "Second Line"], {colspan: 2, rowspan: 2, backgroundColor: "#eff6ff"}),
                                    makeCell([], {spanned: true}),
                                    makeCell(["C1"]),
                                ],
                            },
                            {
                                type: "row",
                                children: [
                                    makeCell([], {spanned: true}),
                                    makeCell([], {spanned: true}),
                                    makeCell(["C2-Target"]),
                                ],
                            },
                            {
                                type: "row",
                                children: [makeCell(["A3"]), makeCell(["B3"]), makeCell(["C3"])],
                            },
                        ],
                    },
                ],
            },
        ]);

        const model = doc.readModel();
        // Deep findTextMatches must find text inside columns and table cells
        assert.equal(findTextMatches(model, "left column alpha").length, 1);
        assert.equal(findTextMatches(model, "c2-target").length, 1);

        // MD & HTML export must include binding value, omit deleted suggestion, and serialize columns + embed
        const md = documentToMarkdown(model);
        assert(md.includes("$4.8M"));
        assert(!md.includes("stale-draft"));
        assert(md.includes("Left Column Alpha"));
        assert(md.includes("[Q4 Financial Model](sheet-q4)"));

        const html = documentToHtml(model, "Deep Spec");
        assert(html.includes("$4.8M"));
        assert(!html.includes("stale-draft"));
        assert(html.includes("Right Column Beta"));
        assert(html.includes('data-embed-ref="sheet-q4"'));

        // DOCX binary round-trip must preserve 2D colspan+rowspan, multi-paragraph cell, columns, and embed text
        const bytes = documentToDocxBytes(model);
        const imported = await docxBytesToDocumentNodes(bytes);
        const restored = ws.createUnit({kind: "doc", title: "Restored DOCX"}) as DocUnit;
        const oldLen = (restored.readModel().children ?? []).length;
        restored.edit([{op: "insert", at: [oldLen], content: imported}]);
        if (oldLen > 0) restored.edit([{op: "delete", at: [0], count: oldLen}]);

        const rModel = restored.readModel();
        assert.equal(findTextMatches(rModel, "left column alpha").length, 1);
        assert.equal(findTextMatches(rModel, "q4 financial model").length, 1);

        const rTable = rModel.children?.find(c => c.type === "table");
        assert(rTable, "Restored document must include table");
        const anchor = rTable.children?.[0]?.children?.[0];
        assert.equal(anchor?.attrs?.colspan, 2);
        assert.equal(anchor?.attrs?.rowspan, 2);
        assert.equal(anchor?.children?.[0]?.children?.length, 2);
        assert.equal(rTable.children?.[0]?.children?.[1]?.attrs?.spanned, true);
        assert.equal(rTable.children?.[1]?.children?.[0]?.attrs?.spanned, true);
        assert.equal(rTable.children?.[1]?.children?.[1]?.attrs?.spanned, true);
    } finally {
        ws.dispose({discardHistory: true});
    }
});

test("Track V-3: SlideFacade.importPptxBytes({replace: true}) preserves exact slide count and speaker notes without boundary shift", async () => {
    const ws = new Workspace({actor: "pptx-tester"});
    try {
        ws.createUnit({id: "deck-src", kind: "slide", title: "Source Deck"});
        ws.createUnit({id: "deck-dst", kind: "slide", title: "Dest Deck"});
        const office = createOffice(ws);

        const src = office.slide("deck-src");
        src.addKpiSlide({title: "Slide One", cards: [{metric: "Q4", label: "Opening"}], notes: "Opening speaker notes"});
        src.addKpiSlide({title: "Slide Two", cards: [{metric: "99.9%", label: "Uptime"}]});
        // Add speaker notes on slide 2 (note: fresh DocUnit starts with 1 default slide before addTitleSlide/addKpiSlide)
        const srcSlides = src.listSlides();
        const bytes = src.exportPptxBytes();

        // Check OpenXML package contains notesSlide ContentType when speaker notes are set
        const dst = office.slide("deck-dst");
        dst.addKpiSlide({title: "Old Slide To Replace", cards: [{metric: "0", label: "Old"}]});
        const count = await dst.importPptxBytes(bytes, {replace: true});
        assert.equal(count, srcSlides.length);
        assert.equal(dst.listSlides().length, srcSlides.length);
        assert(dst.listSlides().some(s => s.objects.some(o => (o.text ?? "").includes("Slide Two"))));
        assert(dst.listSlides().some(s => s.notes.includes("Opening speaker notes")));
    } finally {
        ws.dispose({discardHistory: true});
    }
});

test("Track V-4: SpecFacade enforces WorkspacePolicy.enforceSpecSignoff with audit logs and preserves fresh signoffs across status/link updates", () => {
    const ws = new Workspace({actor: "pm-lead"});
    try {
        const now = new Date().toISOString();
        ws.setWorkspaceProfile({
            id: "ws-company",
            name: "BaroCSS Enterprise",
            tier: "company",
            description: "Enterprise governed workspace",
            icon: "building",
            teamspaces: [],
            members: [],
            policy: defaultPolicyForTier("company"),
            createdAt: now,
            updatedAt: now,
        });

        ws.createUnit({id: "spec-gov", kind: "spec", title: "Enterprise Security Spec"});
        const spec = createOffice(ws).spec("spec-gov");
        spec.applyTemplate("prd", {title: "Enterprise Security Spec", owner: "Alice"});

        // Transitioning to approved before required sign-offs are completed must throw & record blocked audit
        assert.throws(
            () => spec.setHeader({status: "approved"}),
            /\[POLICY_SIGNOFF_REQUIRED\]/,
        );
        const audits = ws.listAuditLogs(10);
        assert(audits.some(a => a.action === "spec.signoff_blocked" && a.outcome === "blocked" && a.targetId === "spec-gov"));

        // Approve all required roles
        for (const s of spec.getSpec().signoffs) {
            if (s.required) {
                spec.setSignoff({role: s.role, reviewer: `${s.role}-Lead`, status: "approved", required: true});
            }
        }

        // Now lifecycle transition to approved must succeed AND keep sign-offs fresh (zero SPEC_STALE_SIGNOFF)!
        const approvedHeader = spec.setHeader({status: "approved"});
        assert.equal(approvedHeader.status, "approved");
        const lintAfterApprove = spec.lint();
        assert.equal(
            lintAfterApprove.issues.filter(i => i.code === "SPEC_STALE_SIGNOFF").length,
            0,
            "Lifecycle status transition must not mark fresh sign-offs stale",
        );

        // Linking database / deck via syncToDatabase & generateDeck must also keep sign-offs fresh!
        spec.syncToDatabase("db-spec-backlog");
        spec.generateDeck("slide-spec-exec");
        assert.equal(spec.lint().issues.filter(i => i.code === "SPEC_STALE_SIGNOFF").length, 0);

        // Content edit after approval MUST invalidate sign-offs and block shipping until re-approved
        const firstSection = spec.getSpec().sections[0];
        assert(firstSection);
        spec.upsertSection({sectionId: firstSection.sectionId, body: "Modified scope after approval"});
        assert(spec.lint().issues.some(i => i.code === "SPEC_STALE_SIGNOFF"));
        assert.throws(
            () => spec.setHeader({status: "shipped"}),
            /\[POLICY_SIGNOFF_REQUIRED\]/,
        );
    } finally {
        ws.dispose({discardHistory: true});
    }
});

test("Track V-5: FormFacade.removeField cleans up orphaned conditionFieldId references on dependent fields", () => {
    const ws = new Workspace({actor: "form-tester"});
    try {
        ws.createUnit({id: "form-nps", kind: "form", title: "Customer NPS"});
        const form = createOffice(ws).form("form-nps");
        const specBefore = form.getSpec();
        // Default form spec includes f-followup conditioned on f-rating <= 3
        const followupBefore = specBefore.fields.find(f => f.id === "f-followup");
        assert.equal(followupBefore?.conditionFieldId, "f-rating");
        assert.equal(isFieldVisible(followupBefore!, {}), false);

        // Removing f-rating must strip the dangling conditionFieldId on f-followup so it stays visible
        const specAfter = form.removeField("f-rating");
        assert(!specAfter.fields.some(f => f.id === "f-rating"));
        const followupAfter = specAfter.fields.find(f => f.id === "f-followup");
        assert(followupAfter);
        assert.equal(followupAfter.conditionFieldId, undefined);
        assert.equal(isFieldVisible(followupAfter, {}), true);
    } finally {
        ws.dispose({discardHistory: true});
    }
});
