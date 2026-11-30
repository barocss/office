#!/usr/bin/env node
/**
 * DocOffice Headless Agent CLI
 * Talk directly to a running DocOffice MCP/Sync server from any terminal or AI coding agent.
 *
 * Usage:
 *   node packages/sdk/dist/cli.js list [--server http://127.0.0.1:5420]
 *   node packages/sdk/dist/cli.js read <unitId> [--server URL]
 *   node packages/sdk/dist/cli.js lint [unitId] [--server URL]
 *   node packages/sdk/dist/cli.js preview <unitId> [--worktree <id>] [--slide <idx>] [--lint-overlay] [--out <file.svg>]
 *   node packages/sdk/dist/cli.js worktree list|merge <id>|discard <id> [--server URL]
 *   node packages/sdk/dist/cli.js mcp <toolName> '<jsonArgs>' [--server URL]
 */

import {mkdirSync, writeFileSync} from "node:fs";
import {dirname, resolve} from "node:path";

interface CliFlags {
    server: string;
    worktree?: string;
    slide?: number;
    lintOverlay: boolean;
    out?: string;
    positional: string[];
}

function parseArgs(argv: string[]): CliFlags {
    let server = process.env.DOC_OFFICE_SERVER ?? "http://127.0.0.1:5420";
    let worktree: string | undefined;
    let slide: number | undefined;
    let lintOverlay = false;
    let out: string | undefined;
    const positional: string[] = [];
    for (let i = 0; i < argv.length; i++) {
        const arg = argv[i];
        if (arg === "--server" && argv[i + 1]) {
            server = argv[++i];
        } else if (arg === "--worktree" && argv[i + 1]) {
            worktree = argv[++i];
        } else if (arg === "--slide" && argv[i + 1]) {
            slide = Number.parseInt(argv[++i], 10) || 0;
        } else if (arg === "--lint-overlay") {
            lintOverlay = true;
        } else if (arg === "--out" && argv[i + 1]) {
            out = argv[++i];
        } else {
            positional.push(arg);
        }
    }
    return {server: server.replace(/\/$/, ""), worktree, slide, lintOverlay, out, positional};
}

async function callMcpTool(server: string, name: string, args: Record<string, unknown>): Promise<unknown> {
    const res = await fetch(`${server}/api/mcp`, {
        method: "POST",
        headers: {"content-type": "application/json"},
        body: JSON.stringify({
            jsonrpc: "2.0",
            id: Date.now(),
            method: "tools/call",
            params: {name, arguments: args},
        }),
    });
    const json = (await res.json()) as {
        result?: {isError?: boolean; structuredContent?: unknown; content?: Array<{text?: string}>};
        error?: {message: string};
    };
    if (json.error) throw new Error(json.error.message);
    if (json.result?.isError) {
        throw new Error(json.result.content?.[0]?.text ?? "MCP tool error");
    }
    return json.result?.structuredContent ?? json.result;
}

async function main(): Promise<void> {
    const flags = parseArgs(process.argv.slice(2));
    const {server, positional} = flags;
    const [cmd, arg1, arg2] = positional;

    if (!cmd || cmd === "help" || cmd === "--help") {
        console.log(
            [
                "DocOffice Headless Agent CLI",
                "  list                                 List docs, sheets, and slides on the sync server",
                "  read <unitId>                        Read structured slice of a doc, sheet, or slide",
                "  lint [unitId]                        Run Doc/Sheet/Slide Layout & Formula Linter",
                "  preview <unitId> [options]           Render headless SVG visual preview (Docs/Sheets/Slides)",
                "  worktree list                        List pending AI Worktree drafts",
                "  worktree merge <id>                  Merge a Worktree draft into live workspace",
                "  worktree discard <id>                Discard a Worktree draft",
                "  mcp <tool> '<json>'                  Call any DocOffice semantic MCP tool directly",
                "Options:",
                "  --server <url>                       Sync/MCP server URL (default: http://127.0.0.1:5420)",
                "  --worktree <id>                      Target an isolated Worktree draft",
                "  --slide <index>                      0-based slide index for Slides preview",
                "  --lint-overlay                       Draw Lint bounding boxes & badges onto SVG preview",
                "  --out <path.svg>                     Write rendered SVG to file and print JSON summary",
            ].join("\n"),
        );
        return;
    }

    if (cmd === "list") {
        const out = await callMcpTool(server, "workspace_list", {});
        console.log(JSON.stringify(out, null, 2));
        return;
    }

    if (cmd === "read") {
        if (!arg1) throw new Error("Usage: read <unitId>");
        const out = await callMcpTool(server, "unit_read_slice", {unitId: arg1});
        console.log(JSON.stringify(out, null, 2));
        return;
    }

    if (cmd === "lint") {
        const args: Record<string, unknown> = {};
        if (arg1) args.unitId = arg1;
        if (flags.worktree) args.worktreeId = flags.worktree;
        const out = (await callMcpTool(server, "office_lint", args)) as {ok?: boolean};
        console.log(JSON.stringify(out, null, 2));
        if (out && out.ok === false) process.exitCode = 1;
        return;
    }

    if (cmd === "preview") {
        if (!arg1) throw new Error("Usage: preview <unitId> [--worktree <id>] [--slide <idx>] [--lint-overlay] [--out <file.svg>]");
        const args: Record<string, unknown> = {
            unitId: arg1,
            slideIndex: flags.slide ?? 0,
            showLintOverlay: flags.lintOverlay,
            includeSvg: true,
        };
        if (flags.worktree) args.worktreeId = flags.worktree;
        const res = (await callMcpTool(server, "office_render_preview", args)) as {
            unitId: string;
            kind: string;
            width: number;
            height: number;
            previewUrl: string;
            lint: {ok: boolean; errorCount: number; warningCount: number};
            metadata: Record<string, unknown>;
            svg: string;
        };
        if (flags.out) {
            const absOut = resolve(flags.out);
            mkdirSync(dirname(absOut), {recursive: true});
            writeFileSync(absOut, res.svg, "utf8");
            console.log(
                JSON.stringify(
                    {
                        unitId: res.unitId,
                        kind: res.kind,
                        width: res.width,
                        height: res.height,
                        outPath: absOut,
                        previewUrl: `${server}${res.previewUrl}`,
                        lint: res.lint,
                        metadata: res.metadata,
                    },
                    null,
                    2,
                ),
            );
            return;
        }
        process.stdout.write(res.svg);
        return;
    }

    if (cmd === "worktree") {
        if (arg1 === "list") {
            const out = await callMcpTool(server, "worktree_list", {});
            console.log(JSON.stringify(out, null, 2));
            return;
        }
        if (arg1 === "merge" && arg2) {
            const out = await callMcpTool(server, "worktree_merge", {worktreeId: arg2});
            console.log(JSON.stringify(out, null, 2));
            return;
        }
        if (arg1 === "discard" && arg2) {
            const out = await callMcpTool(server, "worktree_discard", {worktreeId: arg2});
            console.log(JSON.stringify(out, null, 2));
            return;
        }
        throw new Error("Usage: worktree list | worktree merge <id> | worktree discard <id>");
    }

    if (cmd === "mcp") {
        if (!arg1) throw new Error("Usage: mcp <toolName> '<jsonArgs>'");
        const parsed = arg2 ? (JSON.parse(arg2) as Record<string, unknown>) : {};
        const out = await callMcpTool(server, arg1, parsed);
        console.log(JSON.stringify(out, null, 2));
        return;
    }

    throw new Error(`Unknown command: ${cmd}`);
}

main().catch(err => {
    console.error(`[doc-office-cli] ${err instanceof Error ? err.message : String(err)}`);
    process.exit(1);
});
