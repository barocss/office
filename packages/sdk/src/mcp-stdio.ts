import {existsSync, mkdirSync, readFileSync, writeFileSync} from "node:fs";
import {dirname, resolve} from "node:path";
import type {Readable, Writable} from "node:stream";
import {DocUnit, SheetUnit, Workspace} from "@barocss/office-core";
import type {NodeJSON, SparseCellPatch} from "@barocss/doc-sync";
import {createOffice} from "./facade.js";
import {createOfficeWorktree} from "./worktree.js";
import type {OfficeWorktree} from "./worktree.js";

export interface StdioJsonRpcRequest {
    jsonrpc?: string;
    id?: string | number | null;
    method?: string;
    params?: Record<string, unknown>;
}

export interface StdioJsonRpcResponse {
    jsonrpc: "2.0";
    id: string | number | null;
    result?: unknown;
    error?: {code: number; message: string};
}

interface SerializedWorkspaceFile {
    version: 1;
    units: Array<
        | {id: string; kind: "doc" | "slide"; title: string; children: NodeJSON[]}
        | {id: string; kind: "sheet"; title: string; cells: Array<{row: number; col: number; cell: Record<string, unknown>}>}
    >;
}

const LOCAL_MCP_TOOLS = [
    {
        name: "workspace_list",
        description: "List all Docs, Sheets, and Slides in the workspace plus pending Worktrees.",
        inputSchema: {type: "object", properties: {}},
    },
    {
        name: "unit_create",
        description: "Create a new Doc, Sheet, or Slide unit in the standalone workspace.",
        inputSchema: {
            type: "object",
            required: ["id", "kind"],
            properties: {
                id: {type: "string"},
                kind: {type: "string", enum: ["doc", "sheet", "slide"]},
                title: {type: "string"},
            },
        },
    },
    {
        name: "office_lint",
        description: "Run structural, formula, and geometric layout linter on one unit or the entire workspace.",
        inputSchema: {type: "object", properties: {unitId: {type: "string"}, worktreeId: {type: "string"}}},
    },
    {
        name: "office_render_preview",
        description: "Render a deterministic headless SVG visual preview for a Doc, Sheet, or Slide with optional Lint overlay.",
        inputSchema: {
            type: "object",
            required: ["unitId"],
            properties: {
                unitId: {type: "string"},
                worktreeId: {type: "string"},
                slideIndex: {type: "number"},
                showLintOverlay: {type: "boolean"},
            },
        },
    },
    {
        name: "office_sync_bindings",
        description: "Synchronize all {{sheetId!CellRef}} cross-unit data bindings in Docs and Slides from live Sheet formulas.",
        inputSchema: {
            type: "object",
            properties: {unitId: {type: "string"}, worktreeId: {type: "string"}, dryRun: {type: "boolean"}},
        },
    },
    {
        name: "office_search",
        description: "Unified semantic search across all Docs, Sheets (formulas + values), and Slides.",
        inputSchema: {type: "object", required: ["query"], properties: {query: {type: "string"}, limit: {type: "number"}, worktreeId: {type: "string"}}},
    },
    {
        name: "office_context_pack",
        description: "Generate a token-efficient structured AI Context Pack summarizing the workspace.",
        inputSchema: {type: "object", properties: {worktreeId: {type: "string"}}},
    },
    {
        name: "slide_generate_from_doc",
        description: "Synthesize a clean, Lint-verified executive Slide Deck directly from a Docs unit.",
        inputSchema: {
            type: "object",
            required: ["docUnitId", "slideUnitId"],
            properties: {
                docUnitId: {type: "string"},
                slideUnitId: {type: "string"},
                worktreeId: {type: "string"},
                replace: {type: "boolean"},
                theme: {type: "string"},
            },
        },
    },
    {
        name: "office_pivot",
        description: "Compute a live Pivot Summary (group-by SUM/AVERAGE/COUNT/MIN/MAX) over a Sheet unit.",
        inputSchema: {
            type: "object",
            required: ["unitId", "groupByCol", "valueCol"],
            properties: {unitId: {type: "string"}, groupByCol: {type: "number"}, valueCol: {type: "number"}, worktreeId: {type: "string"}},
        },
    },
    {
        name: "office_batch",
        description: "Execute a multi-step AI Office macro pipeline in a single round-trip.",
        inputSchema: {type: "object", required: ["steps"], properties: {steps: {type: "array"}}},
    },
    {
        name: "doc_append_section",
        description: "Semantically append a heading, body paragraph, bullets, and/or callout to a Doc unit.",
        inputSchema: {
            type: "object",
            required: ["unitId"],
            properties: {
                unitId: {type: "string"},
                worktreeId: {type: "string"},
                heading: {type: "string"},
                level: {type: "number"},
                body: {type: "string"},
                bullets: {type: "array", items: {type: "string"}},
                callout: {type: "object", properties: {tone: {type: "string"}, text: {type: "string"}}},
            },
        },
    },
    {
        name: "sheet_set_range",
        description: "Set cell values or formulas using A1 notation (e.g. {A1: 'Revenue', B1: '=SUM(B2:B4)'}).",
        inputSchema: {
            type: "object",
            required: ["unitId", "cells"],
            properties: {unitId: {type: "string"}, worktreeId: {type: "string"}, cells: {type: "object"}},
        },
    },
    {
        name: "slide_add_kpi_slide",
        description: "Add a KPI card slide to a Slide deck and auto-fix layout.",
        inputSchema: {
            type: "object",
            required: ["unitId", "title", "cards"],
            properties: {
                unitId: {type: "string"},
                worktreeId: {type: "string"},
                title: {type: "string"},
                cards: {type: "array"},
                notes: {type: "string"},
            },
        },
    },
    {
        name: "worktree_create",
        description: "Create an isolated Worktree branching all Docs, Sheets, and Slides for safe review.",
        inputSchema: {type: "object", required: ["title"], properties: {title: {type: "string"}, author: {type: "string"}}},
    },
    {
        name: "worktree_list",
        description: "List pending Worktrees with diffs and lint reports.",
        inputSchema: {type: "object", properties: {}},
    },
    {
        name: "worktree_merge",
        description: "Merge a Worktree into the workspace (checks 3-way conflicts unless force=true).",
        inputSchema: {
            type: "object",
            required: ["worktreeId"],
            properties: {worktreeId: {type: "string"}, force: {type: "boolean"}},
        },
    },
    {
        name: "worktree_discard",
        description: "Discard a pending Worktree draft.",
        inputSchema: {type: "object", required: ["worktreeId"], properties: {worktreeId: {type: "string"}}},
    },
    {
        name: "slide_add_table",
        description: "Insert a native editable Data Table object onto a slide.",
        inputSchema: {
            type: "object",
            required: ["unitId", "rows"],
            properties: {
                unitId: {type: "string"},
                worktreeId: {type: "string"},
                slideIndex: {type: "number"},
                rows: {type: "array"},
                headerFill: {type: "string"},
            },
        },
    },
    {
        name: "slide_add_chart",
        description: "Insert a native live Chart (bar/line/pie) object onto a slide.",
        inputSchema: {
            type: "object",
            required: ["unitId", "data"],
            properties: {
                unitId: {type: "string"},
                worktreeId: {type: "string"},
                slideIndex: {type: "number"},
                kind: {type: "string", enum: ["bar", "line", "pie"]},
                title: {type: "string"},
                data: {type: "array"},
                accentColor: {type: "string"},
            },
        },
    },
    {
        name: "sheet_set_validation",
        description: "Apply a data validation rule (list, checkbox, or number range) to a Sheet cell range.",
        inputSchema: {
            type: "object",
            required: ["unitId", "range", "type"],
            properties: {
                unitId: {type: "string"},
                worktreeId: {type: "string"},
                range: {type: "string"},
                type: {type: "string", enum: ["list", "checkbox", "number"]},
                options: {type: "array", items: {type: "string"}},
                min: {type: "number"},
                max: {type: "number"},
            },
        },
    },
    {
        name: "board_add_sticky",
        description: "Add a sticky note card onto a CRDT Whiteboard/Board unit.",
        inputSchema: {
            type: "object",
            required: ["unitId", "label"],
            properties: {
                unitId: {type: "string"},
                worktreeId: {type: "string"},
                label: {type: "string"},
                x: {type: "number"},
                y: {type: "number"},
                fill: {type: "string"},
                stroke: {type: "string"},
            },
        },
    },
    {
        name: "board_add_mindmap_node",
        description: "Add a mindmap node onto a CRDT Board unit (optionally auto-branching from parentId with a magnetic connector).",
        inputSchema: {
            type: "object",
            required: ["unitId", "label"],
            properties: {
                unitId: {type: "string"},
                worktreeId: {type: "string"},
                label: {type: "string"},
                parentId: {type: "string"},
                x: {type: "number"},
                y: {type: "number"},
                fill: {type: "string"},
                stroke: {type: "string"},
            },
        },
    },
    {
        name: "board_connect",
        description: "Connect two cards/nodes on a CRDT Board unit with a live magnetic connector.",
        inputSchema: {
            type: "object",
            required: ["unitId", "fromId", "toId"],
            properties: {
                unitId: {type: "string"},
                worktreeId: {type: "string"},
                fromId: {type: "string"},
                toId: {type: "string"},
                stroke: {type: "string"},
            },
        },
    },
    {
        name: "board_auto_layout",
        description: "Automatically arrange a CRDT Board mindmap tree left-to-right with balanced spacing and zero overlaps.",
        inputSchema: {
            type: "object",
            required: ["unitId"],
            properties: {unitId: {type: "string"}, worktreeId: {type: "string"}},
        },
    },
    {
        name: "office_list_plugins",
        description: "List registered OfficeSDK plugins, custom formulas, lint rules, and custom plugin tools.",
        inputSchema: {type: "object", properties: {}},
    },
    {
        name: "doc_read",
        description: "Read the plain text and block outline of a DocUnit.",
        inputSchema: {
            type: "object",
            required: ["unitId"],
            properties: {unitId: {type: "string"}, worktreeId: {type: "string"}},
        },
    },
    {
        name: "doc_replace_text",
        description: "Find and replace text across a DocUnit.",
        inputSchema: {
            type: "object",
            required: ["unitId", "find", "replacement"],
            properties: {
                unitId: {type: "string"},
                worktreeId: {type: "string"},
                find: {type: "string"},
                replacement: {type: "string"},
            },
        },
    },
    {
        name: "sheet_read_range",
        description: "Read evaluated values and formulas from an A1 Sheet range (e.g. A1:D6).",
        inputSchema: {
            type: "object",
            required: ["unitId", "range"],
            properties: {
                unitId: {type: "string"},
                worktreeId: {type: "string"},
                range: {type: "string"},
            },
        },
    },
    {
        name: "slide_autofix",
        description: "Auto-fix overlapping or out-of-bounds slide objects on a Slide deck.",
        inputSchema: {
            type: "object",
            required: ["unitId"],
            properties: {
                unitId: {type: "string"},
                worktreeId: {type: "string"},
                slideIndex: {type: "number"},
            },
        },
    },
];

export function loadWorkspaceFromFile(filePath: string): Workspace {
    const ws = new Workspace({actor: "stdio_mcp"});
    const abs = resolve(filePath);
    if (!existsSync(abs)) {
        ws.createUnit({id: "doc-main", kind: "doc", title: "Main Document"});
        ws.createUnit({id: "sheet-main", kind: "sheet", title: "Main Sheet"});
        ws.createUnit({id: "slide-main", kind: "slide", title: "Main Deck"});
        return ws;
    }
    const data = JSON.parse(readFileSync(abs, "utf8")) as SerializedWorkspaceFile;
    for (const u of data.units ?? []) {
        if (u.kind === "sheet") {
            const sheet = ws.createUnit({id: u.id, kind: "sheet", title: u.title}) as SheetUnit;
            for (const c of u.cells ?? []) {
                sheet.setCell(c.row, c.col, {...(c.cell as SparseCellPatch)});
            }
        } else {
            const doc = ws.createUnit({id: u.id, kind: u.kind, title: u.title}) as DocUnit;
            if (Array.isArray(u.children) && u.children.length > 0) {
                doc.edit([
                    {op: "delete", at: [0], count: doc.readModel().children?.length ?? 1},
                    {op: "insert", at: [0], content: structuredClone(u.children)},
                ]);
            }
        }
    }
    return ws;
}

export function saveWorkspaceToFile(ws: Workspace, filePath: string): void {
    const abs = resolve(filePath);
    mkdirSync(dirname(abs), {recursive: true});
    const out: SerializedWorkspaceFile = {version: 1, units: []};
    for (const meta of ws.listUnits()) {
        const u = ws.openUnit(meta.id);
        if (u instanceof SheetUnit) {
            const entries = u.readRange({
                row: 0,
                column: 0,
                rowCount: Math.max(200, u.rows),
                columnCount: Math.max(52, u.columns),
                limit: 50_000,
            });
            out.units.push({
                id: meta.id,
                kind: "sheet",
                title: meta.title,
                cells: entries.map(e => ({row: e.row, col: e.column, cell: {...e.cell}})),
            });
        } else if (u instanceof DocUnit && (meta.kind === "doc" || meta.kind === "slide")) {
            out.units.push({
                id: meta.id,
                kind: meta.kind,
                title: meta.title,
                children: structuredClone(u.readModel().children ?? []),
            });
        }
    }
    writeFileSync(abs, JSON.stringify(out, null, 2) + "\n", "utf8");
}

/**
 * In-process MCP JSON-RPC 2.0 handler operating either on a standalone Workspace (with optional file persistence)
 * or proxying directly to a live DocOffice HTTP/SSE server.
 */
export class OfficeStdioMcpHandler {
    private readonly serverUrl?: string;
    private readonly filePath?: string;
    private readonly workspace?: Workspace;
    private readonly worktrees = new Map<string, OfficeWorktree>();

    constructor(options: {serverUrl?: string; filePath?: string; workspace?: Workspace}) {
        this.serverUrl = options.serverUrl?.replace(/\/$/, "");
        this.filePath = options.filePath;
        if (!this.serverUrl) {
            this.workspace = options.workspace ?? (options.filePath ? loadWorkspaceFromFile(options.filePath) : new Workspace({actor: "stdio_mcp"}));
        }
    }

    private persist(): void {
        if (this.workspace && this.filePath) {
            saveWorkspaceToFile(this.workspace, this.filePath);
        }
    }

    async handle(req: StdioJsonRpcRequest): Promise<StdioJsonRpcResponse | null> {
        // Notifications (no id) require no response in JSON-RPC 2.0
        const isNotification = req.id === undefined && req.method?.startsWith("notifications/");
        if (isNotification) return null;

        if (this.serverUrl) {
            const res = await fetch(`${this.serverUrl}/api/mcp`, {
                method: "POST",
                headers: {"content-type": "application/json"},
                body: JSON.stringify(req),
            });
            return (await res.json()) as StdioJsonRpcResponse;
        }

        const id = req.id ?? null;
        if (req.method === "initialize") {
            return {
                jsonrpc: "2.0",
                id,
                result: {
                    protocolVersion: "2024-11-05",
                    serverInfo: {name: "barocss-office-stdio-mcp", version: "0.2.0"},
                    capabilities: {tools: {}},
                },
            };
        }
        if (req.method === "tools/list") {
            return {jsonrpc: "2.0", id, result: {tools: LOCAL_MCP_TOOLS}};
        }
        if (req.method === "tools/call") {
            const name = String(req.params?.name ?? "");
            const args = (req.params?.arguments ?? {}) as Record<string, unknown>;
            try {
                const payload = this.executeLocalTool(name, args);
                return {
                    jsonrpc: "2.0",
                    id,
                    result: {
                        content: [{type: "text", text: JSON.stringify(payload)}],
                        structuredContent: payload,
                    },
                };
            } catch (error) {
                return {
                    jsonrpc: "2.0",
                    id,
                    result: {
                        isError: true,
                        content: [{type: "text", text: error instanceof Error ? error.message : String(error)}],
                    },
                };
            }
        }
        return {jsonrpc: "2.0", id, error: {code: -32601, message: `Method not found: ${String(req.method)}`}};
    }

    private executeLocalTool(name: string, args: Record<string, unknown>): unknown {
        const ws = this.workspace;
        if (!ws) throw new Error("Standalone workspace not initialized");
        const sdk = createOffice(ws);

        if (name === "workspace_list") {
            return {units: sdk.listUnits(), pendingWorktrees: this.worktrees.size};
        }
        if (name === "unit_create") {
            const id = String(args.id ?? "");
            const kind = args.kind as "doc" | "sheet" | "slide";
            if (!id || !["doc", "sheet", "slide"].includes(kind)) {
                throw new Error("id and valid kind (doc|sheet|slide) are required");
            }
            ws.createUnit({id, kind, title: typeof args.title === "string" && args.title ? args.title : id});
            this.persist();
            return {created: true, id, kind};
        }
        if (name === "worktree_create") {
            const wt = createOfficeWorktree(ws, {
                title: String(args.title ?? "AI Draft"),
                author: typeof args.author === "string" && args.author ? args.author : "stdio_agent",
            });
            this.worktrees.set(wt.id, wt);
            return {worktreeId: wt.id, title: wt.title, author: wt.author, units: wt.sdk.listUnits()};
        }
        if (name === "worktree_list") {
            return {worktrees: [...this.worktrees.values()].map(w => w.diff())};
        }
        if (name === "worktree_merge") {
            const wtId = String(args.worktreeId ?? "");
            const wt = this.worktrees.get(wtId);
            if (!wt) throw new Error(`Worktree not found: ${wtId}`);
            const out = wt.mergeInto(ws, {force: Boolean(args.force)});
            this.worktrees.delete(wtId);
            this.persist();
            return {worktreeId: wtId, ...out};
        }
        if (name === "worktree_discard") {
            const wtId = String(args.worktreeId ?? "");
            const wt = this.worktrees.get(wtId);
            if (!wt) throw new Error(`Worktree not found: ${wtId}`);
            wt.discard();
            this.worktrees.delete(wtId);
            return {worktreeId: wtId, discarded: true};
        }

        const wtId = typeof args.worktreeId === "string" && args.worktreeId ? args.worktreeId : "";
        const targetSdk = wtId
            ? (() => {
                  const wt = this.worktrees.get(wtId);
                  if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                  return wt.sdk;
              })()
            : sdk;

        if (name === "office_lint") {
            const unitId = typeof args.unitId === "string" && args.unitId ? args.unitId : "";
            return unitId ? targetSdk.lintUnit(unitId) : targetSdk.lintAll();
        }
        if (name === "office_render_preview") {
            const unitId = String(args.unitId ?? "");
            return targetSdk.renderPreview(unitId, {
                slideIndex: typeof args.slideIndex === "number" ? args.slideIndex : 0,
                showLintOverlay: Boolean(args.showLintOverlay),
            });
        }
        if (name === "office_sync_bindings") {
            const unitId = typeof args.unitId === "string" && args.unitId ? args.unitId : undefined;
            const dryRun = Boolean(args.dryRun);
            const report = dryRun ? targetSdk.listBindings(unitId) : targetSdk.syncBindings(unitId);
            if (!wtId && !dryRun) this.persist();
            return report;
        }
        if (name === "office_search") {
            return targetSdk.search(String(args.query ?? ""), typeof args.limit === "number" ? args.limit : 30);
        }
        if (name === "office_context_pack") {
            return targetSdk.contextPack();
        }
        if (name === "office_pivot") {
            const unitId = String(args.unitId ?? "");
            return targetSdk.sheet(unitId).pivot(Number(args.groupByCol ?? 0), Number(args.valueCol ?? 1));
        }
        if (name === "office_batch") {
            const steps = Array.isArray(args.steps)
                ? (args.steps as Array<{tool: string; arguments?: Record<string, unknown>}>)
                : [];
            if (steps.length === 0 || steps.length > 20) throw new Error("steps must contain 1..20 actions");
            const results = steps.map((step, i) => {
                if (!step.tool || step.tool === "office_batch") throw new Error(`Invalid batch step at ${i}`);
                return {index: i, tool: step.tool, result: this.executeLocalTool(step.tool, step.arguments ?? {})};
            });
            return {executed: results.length, results};
        }
        if (name === "slide_generate_from_doc") {
            const res = targetSdk.generateDeckFromDoc({
                docUnitId: String(args.docUnitId ?? ""),
                slideUnitId: String(args.slideUnitId ?? ""),
                replace: Boolean(args.replace),
                theme: (typeof args.theme === "string" ? args.theme : "clean-paper") as
                    | "clean-paper"
                    | "executive-navy"
                    | "warm-editorial"
                    | "tech-violet",
            });
            if (!wtId) this.persist();
            return res;
        }

        const unitId = String(args.unitId ?? "");
        if (!unitId) throw new Error("unitId is required");

        if (name === "doc_append_section") {
            targetSdk.doc(unitId).appendSection({
                heading: typeof args.heading === "string" ? args.heading : undefined,
                level: (args.level === 1 || args.level === 2 || args.level === 3 ? args.level : 2) as 1 | 2 | 3,
                body: typeof args.body === "string" ? args.body : undefined,
                bullets: Array.isArray(args.bullets) ? args.bullets.map(String) : undefined,
                callout:
                    args.callout && typeof args.callout === "object"
                        ? (args.callout as {tone?: "info" | "warning" | "success" | "ai"; text: string})
                        : undefined,
            });
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, lint: targetSdk.doc(unitId).lint()};
        }
        if (name === "sheet_set_range") {
            const cells = (args.cells ?? {}) as Record<string, string | number | boolean | null>;
            const facade = targetSdk.sheet(unitId);
            for (const [ref, val] of Object.entries(cells)) facade.setCell(ref, val);
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, lint: facade.lint()};
        }
        if (name === "slide_add_kpi_slide") {
            const facade = targetSdk.slide(unitId);
            facade.addKpiSlide({
                title: String(args.title ?? "KPI"),
                cards: Array.isArray(args.cards)
                    ? (args.cards as Array<{metric: string; label: string; fill?: string; stroke?: string}>)
                    : [],
                notes: typeof args.notes === "string" ? args.notes : "",
            });
            facade.autoFixLayout();
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, lint: facade.lint()};
        }

        if (name === "slide_add_table") {
            const slideIndex = Number(args.slideIndex ?? 0);
            const rows = Array.isArray(args.rows)
                ? (args.rows as unknown[]).map(r => (Array.isArray(r) ? r.map(c => String(c ?? "")) : []))
                : [];
            const path = targetSdk.slide(unitId).addTable(slideIndex, {
                rows,
                headerFill: typeof args.headerFill === "string" ? args.headerFill : undefined,
            });
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, path};
        }

        if (name === "slide_add_chart") {
            const slideIndex = Number(args.slideIndex ?? 0);
            const kind = (args.kind === "line" || args.kind === "pie" ? args.kind : "bar") as "bar" | "line" | "pie";
            const data = Array.isArray(args.data)
                ? (args.data as Array<{label?: unknown; value?: unknown}>).map(d => ({
                      label: String(d?.label ?? ""),
                      value: Number(d?.value ?? 0) || 0,
                  }))
                : [];
            const path = targetSdk.slide(unitId).addChart(slideIndex, {
                kind,
                title: typeof args.title === "string" ? args.title : undefined,
                data,
                accentColor: typeof args.accentColor === "string" ? args.accentColor : undefined,
            });
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, path};
        }

        if (name === "sheet_set_validation") {
            const range = String(args.range ?? "A1");
            const type = String(args.type ?? "list");
            const rule =
                type === "checkbox"
                    ? ({type: "checkbox"} as const)
                    : type === "number"
                      ? ({
                            type: "number",
                            min: typeof args.min === "number" ? args.min : undefined,
                            max: typeof args.max === "number" ? args.max : undefined,
                        } as const)
                      : ({
                            type: "list",
                            options: Array.isArray(args.options) ? args.options.map(String) : ["완료", "진행 중"],
                        } as const);
            targetSdk.sheet(unitId).range(range).setValidation(rule);
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, range, rule};
        }

        if (name === "board_add_sticky") {
            const res = targetSdk.board(unitId).addStickyNote({
                label: String(args.label ?? "메모"),
                x: typeof args.x === "number" ? args.x : undefined,
                y: typeof args.y === "number" ? args.y : undefined,
                fill: typeof args.fill === "string" ? args.fill : undefined,
                stroke: typeof args.stroke === "string" ? args.stroke : undefined,
            });
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, ...res};
        }

        if (name === "board_add_mindmap_node") {
            const res = targetSdk.board(unitId).addMindmapNode({
                label: String(args.label ?? "토픽"),
                parentId: typeof args.parentId === "string" ? args.parentId : undefined,
                x: typeof args.x === "number" ? args.x : undefined,
                y: typeof args.y === "number" ? args.y : undefined,
                fill: typeof args.fill === "string" ? args.fill : undefined,
                stroke: typeof args.stroke === "string" ? args.stroke : undefined,
            });
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, ...res};
        }

        if (name === "board_connect") {
            const path = targetSdk
                .board(unitId)
                .connectNodes(
                    String(args.fromId ?? ""),
                    String(args.toId ?? ""),
                    typeof args.stroke === "string" ? args.stroke : "#4f46e5",
                );
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, path};
        }

        if (name === "board_auto_layout") {
            const movedCount = targetSdk.board(unitId).autoLayout();
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, movedCount};
        }

        if (name === "office_list_plugins") {
            return {
                plugins: targetSdk.listPlugins(),
                pluginTools: targetSdk.listPluginTools(),
            };
        }

        if (name === "doc_read") {
            const doc = targetSdk.doc(unitId);
            return {
                unitId,
                text: doc.readText(),
                outline: doc.readOutline(),
                blocks: doc.readBlocks(),
            };
        }

        if (name === "doc_replace_text") {
            const count = targetSdk.doc(unitId).replaceText(String(args.find ?? ""), String(args.replacement ?? ""));
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, replacedCount: count};
        }

        if (name === "sheet_read_range") {
            const range = String(args.range ?? "A1:D10");
            return {
                unitId,
                range,
                cells: targetSdk.sheet(unitId).readRangeEvaluated(range),
            };
        }

        if (name === "slide_autofix") {
            const slideIndex = typeof args.slideIndex === "number" ? args.slideIndex : undefined;
            const fixes = targetSdk.slide(unitId).autoFixLayout(slideIndex);
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, fixes};
        }

        throw new Error(`Unknown MCP tool: ${name}`);
    }

    dispose(): void {
        for (const wt of this.worktrees.values()) wt.dispose();
        this.worktrees.clear();
        try {
            this.workspace?.dispose({discardHistory: true});
        } catch {
            // Safe cleanup
        }
    }
}

/**
 * Starts a standard MCP JSON-RPC 2.0 stdio transport supporting both Content-Length framing and NDJSON lines.
 */
export function attachStdioMcpTransport(
    handler: OfficeStdioMcpHandler,
    input: Readable = process.stdin,
    output: Writable = process.stdout,
): {close(): void} {
    let buf = Buffer.alloc(0);
    let closed = false;

    const writeResponse = (resp: StdioJsonRpcResponse, useContentLength: boolean) => {
        if (closed) return;
        const json = JSON.stringify(resp);
        if (useContentLength) {
            const byteLen = Buffer.byteLength(json, "utf8");
            output.write(`Content-Length: ${byteLen}\r\n\r\n${json}`);
        } else {
            output.write(`${json}\n`);
        }
    };

    const dispatchRaw = async (raw: string, useContentLength: boolean) => {
        const trimmed = raw.trim();
        if (!trimmed) return;
        try {
            const req = JSON.parse(trimmed) as StdioJsonRpcRequest;
            const resp = await handler.handle(req);
            if (resp) writeResponse(resp, useContentLength);
        } catch (err) {
            writeResponse(
                {
                    jsonrpc: "2.0",
                    id: null,
                    error: {code: -32700, message: err instanceof Error ? err.message : "Parse error"},
                },
                useContentLength,
            );
        }
    };

    const pump = () => {
        while (buf.length > 0) {
            // Strip leading whitespace / blank lines
            let start = 0;
            while (start < buf.length && (buf[start] === 0x0a || buf[start] === 0x0d || buf[start] === 0x20 || buf[start] === 0x09)) {
                start++;
            }
            if (start > 0) buf = buf.subarray(start);
            if (buf.length === 0) break;

            // Mode A: Content-Length LSP/MCP framing
            if (buf.subarray(0, 15).toString("ascii").toLowerCase().startsWith("content-length:")) {
                const headerEnd = buf.indexOf("\r\n\r\n");
                if (headerEnd === -1) break;
                const headerStr = buf.subarray(0, headerEnd).toString("ascii");
                const m = /content-length:\s*(\d+)/i.exec(headerStr);
                if (!m) {
                    buf = buf.subarray(headerEnd + 4);
                    continue;
                }
                const len = Number.parseInt(m[1], 10);
                const bodyStart = headerEnd + 4;
                if (buf.length < bodyStart + len) break;
                const body = buf.subarray(bodyStart, bodyStart + len).toString("utf8");
                buf = buf.subarray(bodyStart + len);
                void dispatchRaw(body, true);
                continue;
            }

            // Mode B: Newline-delimited JSON (NDJSON)
            const nlIdx = buf.indexOf(0x0a);
            if (nlIdx === -1) break;
            const line = buf.subarray(0, nlIdx).toString("utf8");
            buf = buf.subarray(nlIdx + 1);
            void dispatchRaw(line, false);
        }
    };

    const onData = (chunk: Buffer | string) => {
        const next = typeof chunk === "string" ? Buffer.from(chunk, "utf8") : chunk;
        buf = Buffer.concat([buf, next]);
        pump();
    };

    input.on("data", onData);
    return {
        close() {
            closed = true;
            input.off("data", onData);
            handler.dispose();
        },
    };
}
