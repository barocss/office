import {AI_TOOL_DEFINITIONS, ProposalManager} from "@barocss/office-ai-harness";
import {Doc, readDocumentSlice} from "@barocss/doc-sync";
import type {EditOp, SliceQuery, SparseCellPatch} from "@barocss/doc-sync";
import {createOffice, createOfficeWorktree} from "@barocss/office-sdk";
import type {OfficeWorktree, RenderPreviewOptions, UnitVisualPreview, WorktreeDiffReport} from "@barocss/office-sdk";
import {DocUnit, SheetUnit, Workspace} from "@barocss/office-core";
import type {DurableHubStore} from "./store.ts";
import type {DurableSheetStore} from "./sheet-store.ts";

export interface JsonRpcRequest {
    jsonrpc?: string;
    id?: string | number | null;
    method?: string;
    params?: Record<string, unknown>;
}

export interface JsonRpcResponse {
    jsonrpc: "2.0";
    id: string | number | null;
    result?: unknown;
    error?: {code: number; message: string};
}

const SEMANTIC_MCP_TOOLS = [
    ...AI_TOOL_DEFINITIONS,
    {
        name: "office_lint",
        description: "Run structural, formula, and geometric layout linter on a unit or all units.",
        inputSchema: {
            type: "object",
            properties: {unitId: {type: "string"}, worktreeId: {type: "string"}},
        },
    },
    {
        name: "office_render_preview",
        description:
            "Render a deterministic headless SVG visual preview of any Doc, Sheet, or Slide (live or inside a worktree), with optional Lint bounding-box overlay for visual verification.",
        inputSchema: {
            type: "object",
            required: ["unitId"],
            properties: {
                unitId: {type: "string"},
                worktreeId: {type: "string"},
                slideIndex: {type: "number"},
                showLintOverlay: {type: "boolean"},
                includeSvg: {type: "boolean"},
            },
        },
    },
    {
        name: "doc_append_section",
        description: "Semantically append a heading, paragraphs, bullets, and/or AI callout to a Doc unit (live or inside a worktree).",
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
        description: "Set cell values/formulas using A1 notation (e.g. {B3: 55000000, B5: '=SUM(B2:B4)'}) on live Sheet or inside a worktree.",
        inputSchema: {
            type: "object",
            required: ["unitId", "cells"],
            properties: {
                unitId: {type: "string"},
                worktreeId: {type: "string"},
                cells: {type: "object"},
            },
        },
    },
    {
        name: "slide_add_kpi_slide",
        description: "Add a clean KPI card slide to a Slide deck (live or inside a worktree) and auto-fix layout.",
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
        description: "Create an isolated AI Worktree draft cloning all live Docs, Sheets, and Slides for safe PR-style review.",
        inputSchema: {
            type: "object",
            required: ["title"],
            properties: {title: {type: "string"}, author: {type: "string"}},
        },
    },
    {
        name: "worktree_list",
        description: "List all pending AI Worktree drafts with cross-unit diffs and lint reports.",
        inputSchema: {type: "object", properties: {}},
    },
    {
        name: "worktree_merge",
        description: "Merge a reviewed Worktree draft into live SSE-synced Docs, Sheets, and Slides.",
        inputSchema: {
            type: "object",
            required: ["worktreeId"],
            properties: {worktreeId: {type: "string"}},
        },
    },
    {
        name: "worktree_discard",
        description: "Reject and discard a pending Worktree draft.",
        inputSchema: {
            type: "object",
            required: ["worktreeId"],
            properties: {worktreeId: {type: "string"}},
        },
    },
];

/**
 * Full AI-First Office Harness MCP JSON-RPC 2.0 + Worktree Bridge over live DocHub & StructuralSheet stores.
 */
export class OfficeMcpBridge {
    private readonly docs: DurableHubStore;
    private readonly sheets: DurableSheetStore;
    private readonly actorSeq = new Map<string, number>();
    private readonly worktrees = new Map<string, OfficeWorktree>();
    readonly proposals = new ProposalManager();

    constructor(docs: DurableHubStore, sheets: DurableSheetStore) {
        this.docs = docs;
        this.sheets = sheets;
    }

    /** Materializes a temporary shadow Workspace from all live server DocHubs & Sheets. */
    private snapshotServerWorkspace(actor = "mcp-snapshot"): Workspace {
        const ws = new Workspace({actor});
        for (const docId of this.docs.listDocIds()) {
            if (docId === "__workspace_meta__") continue;
            const kind = docId.startsWith("slide-") ? "slide" : "doc";
            const hub = this.docs.getOrCreate(docId);
            const u = ws.createUnit({id: docId, kind, title: docId}) as DocUnit;
            const children = structuredClone(hub.doc.toJSON().children ?? []);
            if (children.length > 0) {
                u.edit([
                    {op: "delete", at: [0], count: u.readModel().children?.length ?? 1},
                    {op: "insert", at: [0], content: children},
                ]);
            }
        }
        for (const sheetId of this.sheets.listSheetIds()) {
            const room = this.sheets.getOrCreate(sheetId);
            const u = ws.createUnit({id: sheetId, kind: "sheet", title: sheetId}) as SheetUnit;
            const entries = room.sheet.getRange({row: 0, column: 0, rowCount: 200, columnCount: 52, limit: 10_000});
            for (const e of entries) u.setCell(e.row, e.column, {...e.cell});
        }
        return ws;
    }

    private commitDocChildrenToHub(unitId: string, children: unknown[], actor: string): number {
        const hub = this.docs.getOrCreate(unitId);
        const seq = (this.actorSeq.get(actor) ?? 0) + 1;
        this.actorSeq.set(actor, seq);
        const detached = Doc.fromSnapshot(actor, hub.doc.snapshot(), hub.doc.schema);
        const liveCount = detached.toJSON().children?.length ?? 0;
        const edits: EditOp[] = [
            ...(liveCount > 0 ? [{op: "delete" as const, at: [0], count: liveCount}] : []),
            ...(children.length > 0 ? [{op: "insert" as const, at: [0], content: structuredClone(children) as never}] : []),
        ];
        const {ops} = detached.edit(edits);
        const env = hub.submit({actor, seq, ops});
        return env?.serverSeq ?? hub.serverSeq;
    }

    listWorktrees(): WorktreeDiffReport[] {
        return [...this.worktrees.values()].map(wt => wt.diff());
    }

    renderPreview(
        unitId: string,
        options: RenderPreviewOptions & {worktreeId?: string} = {},
    ): UnitVisualPreview {
        if (options.worktreeId) {
            const wt = this.worktrees.get(options.worktreeId);
            if (!wt) throw new Error(`Worktree not found: ${options.worktreeId}`);
            return wt.sdk.renderPreview(unitId, options);
        }
        const snapWs = this.snapshotServerWorkspace("preview-runner");
        try {
            return createOffice(snapWs).renderPreview(unitId, options);
        } finally {
            snapWs.dispose({discardHistory: true});
        }
    }

    mergeWorktree(worktreeId: string): {mergedUnits: string[]; worktreeId: string} {
        const wt = this.worktrees.get(worktreeId);
        if (!wt) throw new Error(`Worktree not found: ${worktreeId}`);
        const report = wt.diff();
        const mergedUnits: string[] = [];

        for (const uDiff of report.unitDiffs) {
            const shadowUnit = wt.shadowWorkspace.openUnit(uDiff.unitId);
            if (shadowUnit instanceof SheetUnit) {
                const room = this.sheets.getOrCreate(uDiff.unitId);
                const entries = shadowUnit.readRange({row: 0, column: 0, rowCount: 200, columnCount: 52, limit: 10_000});
                const ops = [];
                for (const e of entries) {
                    ops.push(...room.sheet.setCell(e.row, e.column, {...e.cell}));
                }
                if (ops.length > 0) this.sheets.submitOps(uDiff.unitId, ops);
                mergedUnits.push(uDiff.unitId);
            } else if (shadowUnit instanceof DocUnit) {
                const children = shadowUnit.readModel().children ?? [];
                this.commitDocChildrenToHub(uDiff.unitId, children, wt.author);
                mergedUnits.push(uDiff.unitId);
            }
        }

        wt.discard();
        this.worktrees.delete(worktreeId);
        return {worktreeId, mergedUnits};
    }

    discardWorktree(worktreeId: string): {discarded: boolean; worktreeId: string} {
        const wt = this.worktrees.get(worktreeId);
        if (!wt) throw new Error(`Worktree not found: ${worktreeId}`);
        wt.discard();
        this.worktrees.delete(worktreeId);
        return {worktreeId, discarded: true};
    }

    handle(req: JsonRpcRequest): JsonRpcResponse {
        const id = req.id ?? null;
        if (req.method === "initialize") {
            return {
                jsonrpc: "2.0",
                id,
                result: {
                    protocolVersion: "2024-11-05",
                    serverInfo: {name: "doc-office-mcp", version: "0.2.0"},
                    capabilities: {tools: {}},
                },
            };
        }

        if (req.method === "notifications/initialized") {
            return {jsonrpc: "2.0", id, result: {ok: true}};
        }

        if (req.method === "tools/list") {
            return {
                jsonrpc: "2.0",
                id,
                result: {
                    tools: SEMANTIC_MCP_TOOLS.map(t => ({
                        name: t.name,
                        description: t.description,
                        inputSchema: t.inputSchema,
                    })),
                },
            };
        }

        if (req.method === "tools/call") {
            const name = String(req.params?.name ?? "");
            const args = (req.params?.arguments ?? {}) as Record<string, unknown>;
            try {
                const payload = this.executeTool(name, args);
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

        return {
            jsonrpc: "2.0",
            id,
            error: {code: -32601, message: `Method not found: ${String(req.method)}`},
        };
    }

    private executeTool(name: string, args: Record<string, unknown>): unknown {
        if (name === "workspace_list") {
            return {
                docs: this.docs.listDocIds().filter(id => id !== "__workspace_meta__").map(id => ({
                    id,
                    kind: id.startsWith("slide-") ? "slide" : "doc",
                })),
                sheets: this.sheets.listSheetIds().map(id => ({id, kind: "sheet"})),
                pendingWorktrees: this.worktrees.size,
            };
        }

        // ── Worktree Lifecycle Tools ─────────────────────────────────────
        if (name === "worktree_create") {
            const title = String(args.title ?? "AI Draft Worktree");
            const author = typeof args.author === "string" && args.author ? args.author : "antigravity-mcp";
            const snapWs = this.snapshotServerWorkspace("snap-src");
            try {
                const wt = createOfficeWorktree(snapWs, {title, author});
                this.worktrees.set(wt.id, wt);
                return {worktreeId: wt.id, title: wt.title, author: wt.author, units: wt.sdk.listUnits()};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        if (name === "worktree_list") {
            return {worktrees: this.listWorktrees()};
        }

        if (name === "worktree_merge") {
            const wtId = String(args.worktreeId ?? "");
            if (!wtId) throw new Error("worktreeId is required");
            return this.mergeWorktree(wtId);
        }

        if (name === "worktree_discard") {
            const wtId = String(args.worktreeId ?? "");
            if (!wtId) throw new Error("worktreeId is required");
            return this.discardWorktree(wtId);
        }

        // ── Linter & Visual Preview Tools ────────────────────────────────
        if (name === "office_render_preview") {
            const unitId = String(args.unitId ?? "");
            if (!unitId) throw new Error("unitId is required");
            const worktreeId = typeof args.worktreeId === "string" && args.worktreeId ? args.worktreeId : undefined;
            const slideIndex = typeof args.slideIndex === "number" ? args.slideIndex : 0;
            const showLintOverlay = Boolean(args.showLintOverlay);
            const includeSvg = args.includeSvg !== false;
            const preview = this.renderPreview(unitId, {worktreeId, slideIndex, showLintOverlay});
            const params = new URLSearchParams();
            if (worktreeId) params.set("worktreeId", worktreeId);
            if (slideIndex > 0) params.set("slideIndex", String(slideIndex));
            if (showLintOverlay) params.set("lintOverlay", "1");
            const qs = params.toString();
            const previewUrl = `/api/preview/${encodeURIComponent(unitId)}.svg${qs ? `?${qs}` : ""}`;
            return {
                unitId: preview.unitId,
                kind: preview.kind,
                width: preview.width,
                height: preview.height,
                previewUrl,
                lint: preview.lint,
                metadata: preview.metadata,
                ...(includeSvg ? {svg: preview.svg} : {}),
            };
        }

        if (name === "office_lint") {
            const wtId = typeof args.worktreeId === "string" ? args.worktreeId : "";
            const unitId = typeof args.unitId === "string" ? args.unitId : "";
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                return unitId ? wt.sdk.lintUnit(unitId) : wt.sdk.lintAll();
            }
            const snapWs = this.snapshotServerWorkspace("lint-runner");
            try {
                const sdk = createOffice(snapWs);
                return unitId ? sdk.lintUnit(unitId) : sdk.lintAll();
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        const unitId = String(args.unitId ?? "");
        if (!unitId) throw new Error("unitId is required");
        const wtId = typeof args.worktreeId === "string" && args.worktreeId ? args.worktreeId : "";

        // ── Semantic Facade Tools (Worktree OR Direct Live SSE) ──────────
        if (name === "doc_append_section") {
            const input = {
                heading: typeof args.heading === "string" ? args.heading : undefined,
                level: (args.level === 1 || args.level === 2 || args.level === 3 ? args.level : 2) as 1 | 2 | 3,
                body: typeof args.body === "string" ? args.body : undefined,
                bullets: Array.isArray(args.bullets) ? args.bullets.map(String) : undefined,
                callout:
                    args.callout && typeof args.callout === "object"
                        ? (args.callout as {tone?: "info" | "warning" | "success" | "ai"; text: string})
                        : undefined,
            };
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                wt.sdk.doc(unitId).appendSection(input);
                return {worktreeId: wtId, unitId, diff: wt.diff()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-doc-edit");
            try {
                const sdk = createOffice(snapWs);
                sdk.doc(unitId).appendSection(input);
                const seq = this.commitDocChildrenToHub(unitId, sdk.doc(unitId).unit.readModel().children ?? [], "antigravity-mcp");
                return {unitId, applied: true, seq, lint: sdk.doc(unitId).lint()};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        if (name === "sheet_set_range") {
            const cells = (args.cells ?? {}) as Record<string, string | number | boolean | null>;
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const facade = wt.sdk.sheet(unitId);
                for (const [ref, val] of Object.entries(cells)) facade.setCell(ref, val);
                return {worktreeId: wtId, unitId, lint: facade.lint(), diff: wt.diff()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-sheet-edit");
            try {
                const sdk = createOffice(snapWs);
                const facade = sdk.sheet(unitId);
                for (const [ref, val] of Object.entries(cells)) facade.setCell(ref, val);
                const room = this.sheets.getOrCreate(unitId);
                const entries = facade.unit.readRange({row: 0, column: 0, rowCount: 200, columnCount: 52, limit: 10_000});
                const ops = [];
                for (const e of entries) ops.push(...room.sheet.setCell(e.row, e.column, {...e.cell} as SparseCellPatch));
                this.sheets.submitOps(unitId, ops);
                return {unitId, applied: true, lint: facade.lint()};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        if (name === "slide_add_kpi_slide") {
            const title = String(args.title ?? "KPI 요약");
            const cards = Array.isArray(args.cards)
                ? (args.cards as Array<{metric: string; label: string; fill?: string; stroke?: string}>)
                : [];
            const notes = typeof args.notes === "string" ? args.notes : "";
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                wt.sdk.slide(unitId).addKpiSlide({title, cards, notes});
                wt.sdk.slide(unitId).autoFixLayout();
                return {worktreeId: wtId, unitId, lint: wt.sdk.slide(unitId).lint(), diff: wt.diff()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-slide-edit");
            try {
                const sdk = createOffice(snapWs);
                sdk.slide(unitId).addKpiSlide({title, cards, notes});
                sdk.slide(unitId).autoFixLayout();
                const seq = this.commitDocChildrenToHub(unitId, sdk.slide(unitId).unit.readModel().children ?? [], "antigravity-mcp");
                return {unitId, applied: true, seq, lint: sdk.slide(unitId).lint()};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        // ── Low-level Read / Preview / Direct Ops ────────────────────────
        if (name === "unit_read_slice") {
            if (this.sheets.listSheetIds().includes(unitId) || unitId.startsWith("sheet-")) {
                const room = this.sheets.getOrCreate(unitId);
                return {
                    kind: "sheet",
                    unitId,
                    rows: room.sheet.rows,
                    columns: room.sheet.columns,
                    entries: room.sheet.getRange({row: 0, column: 0, rowCount: 50, columnCount: 26, limit: 500}),
                };
            }
            const hub = this.docs.getOrCreate(unitId);
            const slice = readDocumentSlice(hub.doc, (args.docQuery as SliceQuery | undefined) ?? {start: 0, limit: 20});
            return {
                kind: "tree",
                unitId,
                epoch: hub.epoch,
                serverSeq: hub.serverSeq,
                schemaVersion: hub.schemaVersion,
                slice,
            };
        }

        if (name === "unit_preview_edits") {
            const hub = this.docs.getOrCreate(unitId);
            const docEdits = args.docEdits as EditOp[] | undefined;
            if (!docEdits?.length) throw new Error("docEdits is required");
            const detached = Doc.fromSnapshot("mcp-preview", hub.doc.snapshot(), hub.doc.schema);
            const before = detached.toJSON();
            detached.edit(docEdits);
            const after = detached.toJSON();
            return {unitId, epoch: hub.epoch, serverSeq: hub.serverSeq, before, after};
        }

        if (name === "unit_propose_edits") {
            const hub = this.docs.getOrCreate(unitId);
            const docEdits = args.docEdits as EditOp[] | undefined;
            if (!docEdits?.length) throw new Error("docEdits is required");
            const actor = typeof args.actor === "string" && args.actor ? args.actor : "mcp-agent";
            const seq = (this.actorSeq.get(actor) ?? 0) + 1;
            this.actorSeq.set(actor, seq);
            const detached = Doc.fromSnapshot(actor, hub.doc.snapshot(), hub.doc.schema);
            const {ops} = detached.edit(docEdits);
            const env = hub.submit({actor, seq, ops});
            return {
                unitId,
                applied: true,
                seq: env?.serverSeq ?? hub.serverSeq,
                epoch: hub.epoch,
                summary: typeof args.summary === "string" ? args.summary : "Applied MCP edit",
            };
        }

        throw new Error(`Unknown or unauthorized tool: ${name}`);
    }
}
