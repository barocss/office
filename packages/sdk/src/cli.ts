#!/usr/bin/env node
/**
 * @barocss/office-sdk Headless Agent CLI & Stdio MCP Server
 *
 * Usage:
 *   office list [--server http://127.0.0.1:5420]
 *   office read <unitId> [--server URL]
 *   office lint [unitId] [--worktree <id>] [--server URL]
 *   office sync-bindings [unitId] [--dry-run] [--worktree <id>] [--server URL]
 *   office preview <unitId> [--worktree <id>] [--slide <idx>] [--lint-overlay] [--out <file.svg>]
 *   office worktree list|merge <id> [--force]|discard <id> [--server URL]
 *   office mcp <toolName> '<jsonArgs>' [--server URL]
 *   office mcp-stdio [--server URL | --file ./workspace.json]
 *   office init <workspace.json>
 */

import {mkdirSync, readFileSync, writeFileSync} from "node:fs";
import {homedir} from "node:os";
import {dirname, join, resolve} from "node:path";
import {fileURLToPath} from "node:url";
import {
    LOCAL_MCP_TOOL_COUNT,
    OfficeStdioMcpHandler,
    attachStdioMcpTransport,
    loadWorkspaceFromFile,
    resolveRemoteMcpEndpoint,
    saveWorkspaceToFile,
} from "./mcp-stdio.js";
import {COMPACT_CORE_TOOL_NAMES} from "./mcp-discovery.js";

interface CliFlags {
    server?: string;
    remote?: string;
    token?: string;
    file?: string;
    toolset?: string;
    worktree?: string;
    unit?: string;
    port?: number;
    slide?: number;
    lintOverlay: boolean;
    dryRun: boolean;
    force: boolean;
    write: boolean;
    out?: string;
    target?: string;
    client?: string;
    positional: string[];
}

function parseArgs(argv: string[]): CliFlags {
    let server: string | undefined = process.env.DOC_OFFICE_SERVER;
    let remote: string | undefined;
    let token: string | undefined = process.env.OFFICE_MCP_TOKEN || process.env.OFFICE_API_KEY;
    let file: string | undefined;
    let toolset: string | undefined = process.env.OFFICE_MCP_TOOLSET;
    let worktree: string | undefined;
    let unit: string | undefined;
    let port: number | undefined;
    let slide: number | undefined;
    let lintOverlay = false;
    let dryRun = false;
    let force = false;
    let write = false;
    let out: string | undefined;
    let target: string | undefined;
    let client: string | undefined;
    const positional: string[] = [];
    for (let i = 0; i < argv.length; i++) {
        const arg = argv[i];
        if (arg === "--server" && argv[i + 1]) {
            server = argv[++i];
        } else if (arg === "--remote" && argv[i + 1]) {
            remote = argv[++i];
        } else if (arg === "--token" && argv[i + 1]) {
            token = argv[++i];
        } else if (arg === "--file" && argv[i + 1]) {
            file = argv[++i];
        } else if (arg === "--toolset" && argv[i + 1]) {
            toolset = argv[++i];
        } else if (arg === "--worktree" && argv[i + 1]) {
            worktree = argv[++i];
        } else if (arg === "--unit" && argv[i + 1]) {
            unit = argv[++i];
        } else if (arg === "--port" && argv[i + 1]) {
            port = Number.parseInt(argv[++i], 10) || 4175;
        } else if (arg === "--slide" && argv[i + 1]) {
            slide = Number.parseInt(argv[++i], 10) || 0;
        } else if (arg === "--lint-overlay") {
            lintOverlay = true;
        } else if (arg === "--dry-run") {
            dryRun = true;
        } else if (arg === "--force") {
            force = true;
        } else if (arg === "--write") {
            write = true;
        } else if (arg === "--out" && argv[i + 1]) {
            out = argv[++i];
        } else if (arg === "--target" && argv[i + 1]) {
            target = argv[++i];
        } else if (arg === "--client" && argv[i + 1]) {
            client = argv[++i];
        } else {
            positional.push(arg);
        }
    }
    return {
        server: server?.replace(/\/$/, ""),
        remote: remote?.replace(/\/$/, ""),
        token: token?.trim() || undefined,
        file,
        toolset,
        worktree,
        unit,
        port,
        slide,
        lintOverlay,
        dryRun,
        force,
        write,
        out,
        target,
        client,
        positional,
    };
}

async function callMcpTool(
    server: string,
    name: string,
    args: Record<string, unknown>,
    token?: string,
): Promise<unknown> {
    const endpoint = resolveRemoteMcpEndpoint(server);
    const headers: Record<string, string> = {"content-type": "application/json"};
    if (token) headers.authorization = `Bearer ${token}`;
    const res = await fetch(endpoint, {
        method: "POST",
        headers,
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
    const server = flags.server ?? "http://127.0.0.1:5420";
    const [cmd, arg1, arg2] = flags.positional;

    if (!cmd || cmd === "help" || cmd === "--help") {
        console.log(
            [
                "@barocss/office-sdk — Headless AI Agent CLI & Stdio MCP Server",
                "  list                                 List docs, sheets, and slides on the sync server",
                "  search <query>                       Semantic search across Docs, Sheets, and Slides",
                "  context                              Dump token-efficient AI Context Pack for the workspace",
                "  doc-to-deck <docId> <slideId>        Auto-generate a Lint-verified Slide Deck from a Doc",
                "  read <unitId>                        Read structured slice of a doc, sheet, or slide",
                "  lint [unitId]                        Run Doc/Sheet/Slide Layout & Formula Linter",
                "  sync-bindings [unitId] [--dry-run]   Sync live {{sheet!Cell}} bindings across Docs & Slides",
                "  preview <unitId> [options]           Render headless SVG visual preview (Docs/Sheets/Slides)",
                "  worktree list                        List pending AI Worktree drafts",
                "  worktree merge <id> [--force]        Merge a Worktree draft into live workspace",
                "  worktree discard <id>                Discard a Worktree draft",
                "  mcp <tool> '<json>'                  Call any DocOffice semantic MCP tool directly",
                "  mcp-stdio [--server URL|--file PATH] Start a standard stdio MCP server (Claude/Codex/Cursor)",
                "  init <workspace.json>                Initialize a portable standalone JSON workspace",
                "Options:",
                "  --server <url>                       Sync/MCP server URL (default: http://127.0.0.1:5420)",
                "  --file <path.json>                   Standalone local workspace JSON for zero-server mcp-stdio",
                "  --toolset <mode>                     MCP tools/list mode: compact (5 tools, default) | full (all) | domains (e.g. sheets,collab)",
                "  --worktree <id>                      Target an isolated Worktree draft",
                "  --slide <index>                      0-based slide index for Slides preview",
                "  --lint-overlay                       Draw Lint bounding boxes & badges onto SVG preview",
                "  --out <path.svg>                     Write rendered SVG to file and print JSON summary",
            ].join("\n"),
        );
        return;
    }

    if (cmd === "init") {
        const target = arg1 || "office-workspace.json";
        const ws = loadWorkspaceFromFile(target);
        saveWorkspaceToFile(ws, target);
        ws.dispose({discardHistory: true});
        console.log(JSON.stringify({initialized: true, file: resolve(target)}, null, 2));
        return;
    }

    if (cmd === "view") {
        const targetFile = flags.file ?? arg1 ?? "workspace.json";
        const absFile = resolve(targetFile);
        const viewerPkg = "@barocss/office-viewer";
        const viewer = (await import(viewerPkg)) as {
            renderSnapshotViewerHtml: (
                snapshot: unknown,
                opts?: {initialUnitId?: string; slideIndex?: number; showLintOverlay?: boolean},
            ) => string;
            startOfficeViewerServer: (opts: {
                filePath: string;
                port?: number;
                initialUnitId?: string;
                showLintOverlay?: boolean;
            }) => Promise<{url: string}>;
        };
        if (flags.out) {
            const snapshot = JSON.parse(readFileSync(absFile, "utf8")) as unknown;
            const html = viewer.renderSnapshotViewerHtml(snapshot, {
                initialUnitId: flags.unit,
                slideIndex: flags.slide ?? 0,
                showLintOverlay: flags.lintOverlay,
            });
            const absOut = resolve(flags.out);
            mkdirSync(dirname(absOut), {recursive: true});
            writeFileSync(absOut, html, "utf8");
            console.log(JSON.stringify({exported: true, file: absFile, outPath: absOut}, null, 2));
            return;
        }
        const handle = await viewer.startOfficeViewerServer({
            filePath: absFile,
            port: flags.port ?? 4175,
            initialUnitId: flags.unit,
            showLintOverlay: flags.lintOverlay,
        });
        console.log(JSON.stringify({viewerUrl: handle.url, file: absFile}, null, 2));
        return;
    }

    if (cmd === "mcp-stdio") {
        const toolset = flags.toolset ?? "compact";
        const remoteTarget = flags.remote ?? server;
        const handler = flags.file
            ? new OfficeStdioMcpHandler({filePath: flags.file, toolset})
            : new OfficeStdioMcpHandler({serverUrl: remoteTarget, token: flags.token, toolset});
        attachStdioMcpTransport(handler, process.stdin, process.stdout);
        return;
    }

    if (cmd === "list") {
        const out = await callMcpTool(server, "workspace_list", {});
        console.log(JSON.stringify(out, null, 2));
        return;
    }

    if (cmd === "search") {
        if (!arg1) throw new Error("Usage: search <query>");
        const args: Record<string, unknown> = {query: arg1};
        if (flags.worktree) args.worktreeId = flags.worktree;
        const out = await callMcpTool(server, "office_search", args);
        console.log(JSON.stringify(out, null, 2));
        return;
    }

    if (cmd === "context") {
        const args: Record<string, unknown> = {};
        if (flags.worktree) args.worktreeId = flags.worktree;
        const out = await callMcpTool(server, "office_context_pack", args);
        console.log(JSON.stringify(out, null, 2));
        return;
    }

    if (cmd === "doc-to-deck") {
        if (!arg1 || !arg2) throw new Error("Usage: doc-to-deck <docUnitId> <slideUnitId>");
        const args: Record<string, unknown> = {docUnitId: arg1, slideUnitId: arg2};
        if (flags.worktree) args.worktreeId = flags.worktree;
        const out = await callMcpTool(server, "slide_generate_from_doc", args);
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

    if (cmd === "sync-bindings") {
        const args: Record<string, unknown> = {dryRun: flags.dryRun};
        if (arg1) args.unitId = arg1;
        if (flags.worktree) args.worktreeId = flags.worktree;
        const out = await callMcpTool(server, "office_sync_bindings", args);
        console.log(JSON.stringify(out, null, 2));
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

    if (cmd === "skill") {
        const skillPath = resolve(dirname(fileURLToPath(import.meta.url)), "../skills/barocss-office/SKILL.md");
        const content = readFileSync(skillPath, "utf8");
        if (arg1 === "show" || !arg1) {
            process.stdout.write(content);
            return;
        }
        if (arg1 === "install") {
            const targetKey = (flags.target ?? "claude").toLowerCase();
            const home = homedir();
            const destDir =
                targetKey === "claude"
                    ? join(home, ".claude", "skills", "barocss-office")
                    : targetKey === "codex"
                      ? join(home, ".codex", "skills", "barocss-office")
                      : targetKey === "cursor"
                        ? resolve(".cursor", "skills", "barocss-office")
                        : targetKey === "antigravity"
                          ? join(home, ".gemini", "antigravity", "skills", "barocss-office")
                          : resolve(flags.target ?? "./.agents/skills/barocss-office");
            mkdirSync(destDir, {recursive: true});
            const destFile = join(destDir, "SKILL.md");
            writeFileSync(destFile, content, "utf8");
            console.log(JSON.stringify({installed: true, target: targetKey, path: destFile}, null, 2));
            return;
        }
        throw new Error("Usage: skill show | skill install [--target claude|codex|cursor|antigravity|<dir>]");
    }

    if (cmd === "worktree") {
        if (arg1 === "list") {
            const out = await callMcpTool(server, "worktree_list", {});
            console.log(JSON.stringify(out, null, 2));
            return;
        }
        if (arg1 === "merge" && arg2) {
            const out = await callMcpTool(server, "worktree_merge", {worktreeId: arg2, force: flags.force});
            console.log(JSON.stringify(out, null, 2));
            return;
        }
        if (arg1 === "discard" && arg2) {
            const out = await callMcpTool(server, "worktree_discard", {worktreeId: arg2});
            console.log(JSON.stringify(out, null, 2));
            return;
        }
        throw new Error("Usage: worktree list | worktree merge <id> [--force] | worktree discard <id>");
    }

    if (cmd === "setup") {
        const clientKey = (flags.client ?? arg1 ?? "claude").toLowerCase();
        const toolset = flags.toolset ?? "compact";
        const isRemote = Boolean(flags.remote);
        const remoteUrl = flags.remote ? resolveRemoteMcpEndpoint(flags.remote) : undefined;
        const wsFile = flags.file ?? "./workspace.json";
        const mcpArgs = isRemote
            ? ["-y", "@barocss/office-sdk", "mcp", "--remote", remoteUrl!, "--toolset", toolset]
            : ["-y", "@barocss/office-sdk", "mcp", "--file", wsFile, "--toolset", toolset];
        const envBlock = isRemote && flags.token ? {OFFICE_MCP_TOKEN: flags.token} : undefined;
        const jsonConfig = {
            mcpServers: {
                "barocss-office": {
                    command: "npx",
                    args: mcpArgs,
                    ...(envBlock ? {env: envBlock} : {}),
                },
            },
        };
        const tomlLines = [
            "[mcp_servers.barocss_office]",
            'command = "npx"',
            `args = [${mcpArgs.map(a => JSON.stringify(a)).join(", ")}]`,
        ];
        if (envBlock) {
            tomlLines.push("", "[mcp_servers.barocss_office.env]", `OFFICE_MCP_TOKEN = ${JSON.stringify(envBlock.OFFICE_MCP_TOKEN)}`);
        }
        const tomlConfig = tomlLines.join("\n");

        const result: Record<string, unknown> = {
            client: clientKey,
            mode: isRemote ? "remote" : "local",
            ...(isRemote ? {remoteUrl} : {workspaceFile: wsFile}),
            ...(envBlock ? {tokenConfigured: true} : {}),
            toolset,
            exposedToolsCount: toolset === "compact" ? COMPACT_CORE_TOOL_NAMES.length : LOCAL_MCP_TOOL_COUNT + 2,
            totalCatalogTools: LOCAL_MCP_TOOL_COUNT,
            mcpToolsCount: LOCAL_MCP_TOOL_COUNT,
            supportsResources: true,
            supportsPrompts: true,
            quickCommand:
                clientKey === "codex"
                    ? `codex mcp add barocss-office -- npx ${mcpArgs.join(" ")}`
                    : clientKey === "claude"
                      ? `claude mcp add barocss-office -- npx ${mcpArgs.join(" ")}`
                      : `npx ${mcpArgs.join(" ")}`,
            configFormat: clientKey === "codex" ? "toml" : "json",
            configPath:
                clientKey === "codex"
                    ? ".codex/config.toml"
                    : clientKey === "cursor"
                      ? ".cursor/mcp.json"
                      : clientKey === "antigravity"
                        ? "~/.gemini/antigravity/mcp_config.json"
                        : ".mcp.json",
            config: clientKey === "codex" ? tomlConfig : jsonConfig,
        };

        if (flags.write) {
            const targetConfigPath =
                clientKey === "codex"
                    ? resolve(".codex/config.toml")
                    : clientKey === "cursor"
                      ? resolve(".cursor/mcp.json")
                      : resolve(".mcp.json");
            mkdirSync(dirname(targetConfigPath), {recursive: true});
            if (clientKey === "codex") {
                writeFileSync(targetConfigPath, `${tomlConfig}\n`, "utf8");
            } else {
                writeFileSync(targetConfigPath, `${JSON.stringify(jsonConfig, null, 2)}\n`, "utf8");
            }
            result.writtenPath = targetConfigPath;
        }
        console.log(JSON.stringify(result, null, 2));
        return;
    }

    if (cmd === "mcp") {
        if (!arg1) {
            const remoteTarget = flags.remote ?? flags.server;
            const handler = new OfficeStdioMcpHandler({
                serverUrl: flags.file ? undefined : remoteTarget,
                token: flags.token,
                filePath: flags.file,
                toolset: flags.toolset ?? "compact",
            });
            attachStdioMcpTransport(handler);
            return;
        }
        const parsed = arg2 ? (JSON.parse(arg2) as Record<string, unknown>) : {};
        const out = await callMcpTool(flags.remote ?? server, arg1, parsed, flags.token);
        console.log(JSON.stringify(out, null, 2));
        return;
    }

    throw new Error(`Unknown command: ${cmd}`);
}

main().catch(err => {
    console.error(`[barocss-office-cli] ${err instanceof Error ? err.message : String(err)}`);
    process.exit(1);
});
