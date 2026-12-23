import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import test from "node:test";
import {Workspace} from "@barocss/office-core";
import {createOffice, exportWorkspaceSnapshot} from "@barocss/office-sdk";
import {
    renderSnapshotViewerHtml,
    renderWorkspaceViewerHtml,
    startOfficeViewerServer,
} from "@barocss/office-viewer";

test("renderWorkspaceViewerHtml and renderSnapshotViewerHtml render Docs, Sheets, and Slides with offline multi-unit and multi-slide panes", () => {
    const ws = new Workspace({actor: "viewer-test"});
    try {
        ws.createUnit({id: "doc-1", kind: "doc", title: "AI Report"});
        ws.createUnit({id: "sheet-1", kind: "sheet", title: "Revenue"});
        ws.createUnit({id: "slide-1", kind: "slide", title: "Exec Deck"});
        const office = createOffice(ws);
        office.doc("doc-1").appendSection({heading: "Executive Summary", level: 1, body: "Headless viewer works."});
        office.sheet("sheet-1").setTable("A1", ["Metric", "Value"], [["ARR", 120], ["Total", "=B2"]]);
        office.slide("slide-1").addKpiSlide({title: "Opening Cover", cards: [{metric: "Q4", label: "Review"}], notes: "Q4 Review"});
        office.slide("slide-1").addKpiSlide({title: "KPI Overview", cards: [{metric: "120", label: "ARR"}]});

        const docHtml = renderWorkspaceViewerHtml(ws, {initialUnitId: "doc-1", showLintOverlay: true});
        assert(docHtml.includes("<!doctype html>"));
        assert(docHtml.includes("<svg"));
        assert(docHtml.includes("Executive Summary"));
        assert(docHtml.includes("AI Report"));
        assert(docHtml.includes("Revenue"));
        // Static HTML export must pre-render all unit panes & multi-slide frames for offline switching
        assert(docHtml.includes('data-unit-pane="doc-1"'));
        assert(docHtml.includes('data-unit-pane="sheet-1"'));
        assert(docHtml.includes('data-unit-pane="slide-1"'));
        assert(docHtml.includes('data-slide-frame="0"'));
        assert(docHtml.includes('data-slide-frame="1"'));
        assert(docHtml.includes("KPI Overview"));

        const snapshot = exportWorkspaceSnapshot(ws);
        const sheetHtml = renderSnapshotViewerHtml(snapshot, {initialUnitId: "sheet-1", theme: "dark"});
        assert(sheetHtml.includes('data-theme="dark"'));
        assert(sheetHtml.includes("120"));
    } finally {
        ws.dispose({discardHistory: true});
    }
});

test("startOfficeViewerServer serves HTML viewer, /api/units, and /api/preview/:id.svg from filePath", async () => {
    const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "barocss-viewer-test-"));
    const wsFile = path.join(tmpDir, "workspace.json");
    const ws = new Workspace({actor: "viewer-server-test"});
    try {
        ws.createUnit({id: "doc-alpha", kind: "doc", title: "Alpha Plan"});
        createOffice(ws).doc("doc-alpha").appendSection({heading: "Alpha Heading", level: 1, body: "Served live."});
        fs.writeFileSync(wsFile, JSON.stringify(exportWorkspaceSnapshot(ws), null, 2), "utf8");
    } finally {
        ws.dispose({discardHistory: true});
    }

    const handle = await startOfficeViewerServer({filePath: wsFile, port: 0});
    try {
        const htmlRes = await fetch(`${handle.url}/?unit=doc-alpha`);
        assert.equal(htmlRes.status, 200);
        const html = await htmlRes.text();
        assert(html.includes("Alpha Heading"));
        assert(html.includes("<svg"));

        const unitsRes = await fetch(`${handle.url}/api/units`);
        assert.equal(unitsRes.status, 200);
        const unitsJson = (await unitsRes.json()) as {units: Array<{id: string; kind: string}>};
        assert.equal(unitsJson.units.length, 1);
        assert.equal(unitsJson.units[0]?.id, "doc-alpha");

        const svgRes = await fetch(`${handle.url}/api/preview/doc-alpha.svg`);
        assert.equal(svgRes.status, 200);
        assert(svgRes.headers.get("content-type")?.includes("image/svg+xml"));
        const svg = await svgRes.text();
        assert(svg.includes("<svg"));
        assert(svg.includes("Alpha Heading"));
    } finally {
        await handle.close();
        fs.rmSync(tmpDir, {recursive: true, force: true});
    }
});
