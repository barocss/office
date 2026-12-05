#!/usr/bin/env node
/**
 * @barocss/office-viewer CLI
 *
 * Usage:
 *   office-viewer [workspace.json] [--unit <id>] [--slide <idx>] [--lint-overlay] [--port <port>] [--out <file.html>]
 */

import {mkdirSync, readFileSync, writeFileSync} from "node:fs";
import {dirname, resolve} from "node:path";
import type {SerializedWorkspaceSnapshot} from "@barocss/office-schemas";
import {renderSnapshotViewerHtml, startOfficeViewerServer} from "./index.js";

function parseArgs(argv: string[]) {
    let file: string | undefined;
    let unit: string | undefined;
    let out: string | undefined;
    let port = 4175;
    let slide = 0;
    let lintOverlay = false;
    let theme: "light" | "dark" = "light";
    const positional: string[] = [];

    for (let i = 0; i < argv.length; i++) {
        const arg = argv[i];
        if (arg === "--file" && argv[i + 1]) file = argv[++i];
        else if (arg === "--unit" && argv[i + 1]) unit = argv[++i];
        else if (arg === "--out" && argv[i + 1]) out = argv[++i];
        else if (arg === "--port" && argv[i + 1]) port = Number.parseInt(argv[++i], 10) || 4175;
        else if (arg === "--slide" && argv[i + 1]) slide = Number.parseInt(argv[++i], 10) || 0;
        else if (arg === "--lint-overlay") lintOverlay = true;
        else if (arg === "--dark") theme = "dark";
        else positional.push(arg);
    }

    return {
        file: file ?? positional[0] ?? "workspace.json",
        unit,
        out,
        port,
        slide,
        lintOverlay,
        theme,
        help: positional.includes("--help") || positional.includes("help"),
    };
}

async function main(): Promise<void> {
    const flags = parseArgs(process.argv.slice(2));
    if (flags.help) {
        console.log(
            [
                "@barocss/office-viewer — Lightweight HTML/SVG Workspace Viewer",
                "  office-viewer [workspace.json] [options]",
                "Options:",
                "  --file <path.json>   Workspace JSON file (default: workspace.json)",
                "  --unit <id>          Initial unit ID to display",
                "  --slide <index>      0-based slide index for Slides",
                "  --lint-overlay       Render lint bounding boxes on SVG",
                "  --dark               Use dark theme",
                "  --port <port>        HTTP preview server port (default: 4175)",
                "  --out <path.html>    Export standalone HTML file instead of starting a server",
            ].join("\n"),
        );
        return;
    }

    const absFile = resolve(flags.file);
    if (flags.out) {
        const snapshot = JSON.parse(readFileSync(absFile, "utf8")) as SerializedWorkspaceSnapshot;
        const html = renderSnapshotViewerHtml(snapshot, {
            initialUnitId: flags.unit,
            slideIndex: flags.slide,
            showLintOverlay: flags.lintOverlay,
            theme: flags.theme,
        });
        const absOut = resolve(flags.out);
        mkdirSync(dirname(absOut), {recursive: true});
        writeFileSync(absOut, html, "utf8");
        console.log(JSON.stringify({exported: true, file: absFile, outPath: absOut}, null, 2));
        return;
    }

    const handle = await startOfficeViewerServer({
        filePath: absFile,
        port: flags.port,
        initialUnitId: flags.unit,
        showLintOverlay: flags.lintOverlay,
        theme: flags.theme,
    });
    console.log(JSON.stringify({viewerUrl: handle.url, file: absFile}, null, 2));
}

main().catch(err => {
    console.error(`[barocss-office-viewer] ${err instanceof Error ? err.message : String(err)}`);
    process.exit(1);
});
