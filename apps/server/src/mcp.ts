import {AI_TOOL_DEFINITIONS, ProposalManager} from "@barocss/office-ai-harness";
import {Client, Doc, readDocumentSlice} from "@barocss/doc-sync";
import type {EditOp, SliceQuery, SparseCellPatch} from "@barocss/doc-sync";
import type {SharedMap} from "@barocss/doc-sync/data";
import type {ServerEvent, Transport} from "@barocss/doc-sync/sync";
import {
    AUTOMATION_MCP_TOOLS,
    buildProjectContextBundle,
    createOffice,
    createOfficeWorktree,
    discoverMcpTools,
    isMcpToolAllowedByToolset,
    resolveExposedMcpTools,
} from "@barocss/office-sdk";
import type {
    AutomationAction,
    AutomationCondition,
    AutomationRule,
    AutomationRunLog,
    AutomationTriggerKind,
    DiscoverToolsQuery,
    OfficeWorktree,
    RenderPreviewOptions,
    SpecAcceptanceCriterion,
    SpecEmbedTargetKind,
    SpecEmbedViewMode,
    SpecReqPriority,
    SpecReqStatus,
    SpecSignoffRole,
    SpecSignoffStatus,
    SpecTemplateKind,
    UnitVisualPreview,
    WorktreeDiffReport,
} from "@barocss/office-sdk";
import {DocUnit, SheetUnit, Workspace} from "@barocss/office-core";
import {WORKSPACE_META_SCHEMA} from "@barocss/office-schemas";
import type {
    OfficeUnitKind,
    ProjectRecord,
    ProjectStatus,
    UnitClassification,
    WorkspaceAuditEntry,
    WorkspacePolicy,
} from "@barocss/office-schemas";
import {isReadOnlyMcpToolCall} from "./auth.ts";
import {DurableCollabStore} from "./collab-store.ts";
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

export interface McpGovernanceHooks {
    workspaceId: string;
    getPolicy: () => WorkspacePolicy | null;
    getUnitClassification: (unitId: string) => UnitClassification | null;
    recordAudit: (entry: Omit<WorkspaceAuditEntry, "id" | "timestamp" | "workspaceId">) => void;
}

export interface OfficeMcpBridgeOptions {
    governance?: McpGovernanceHooks;
}

class McpPolicyError extends Error {
    readonly code: number;

    constructor(code: number, message: string) {
        super(message);
        this.name = "McpPolicyError";
        this.code = code;
    }
}

function isExemptFromWorktreeRequirement(name: string, args: Record<string, unknown>): boolean {
    if (isReadOnlyMcpToolCall(name, args)) return true;
    if (name.startsWith("worktree_")) return true;
    if (name === "collab_add_comment" || name.startsWith("collab_list_")) return true;
    if (typeof args.worktreeId === "string" && args.worktreeId.trim().length > 0) return true;
    return false;
}

function extractTargetUnitIds(args: Record<string, unknown>): string[] {
    const candidates = [
        args.unitId,
        args.specUnitId,
        args.sheetUnitId,
        args.dbUnitId,
        args.targetUnitId,
        args.docUnitId,
        args.slideUnitId,
        args.boardUnitId,
    ];
    const seen = new Set<string>();
    const out: string[] = [];
    for (const raw of candidates) {
        if (typeof raw === "string") {
            const trimmed = raw.trim();
            if (trimmed && !seen.has(trimmed)) {
                seen.add(trimmed);
                out.push(trimmed);
            }
        }
    }
    return out;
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
        description: "Find and replace text across a DocUnit (including lists, callouts, toggles, columns, and tables).",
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
            required: ["unitId"],
            properties: {
                unitId: {type: "string"},
                worktreeId: {type: "string"},
                range: {type: "string"},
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
        name: "slide_add_table",
        description: "Insert a native editable Data Table object onto a slide (live or inside a worktree).",
        inputSchema: {
            type: "object",
            required: ["unitId", "rows"],
            properties: {
                unitId: {type: "string"},
                worktreeId: {type: "string"},
                slideIndex: {type: "number"},
                rows: {type: "array"},
                headerFill: {type: "string"},
                x: {type: "number"},
                y: {type: "number"},
                width: {type: "number"},
                height: {type: "number"},
            },
        },
    },
    {
        name: "slide_add_chart",
        description: "Insert a native live Chart (bar/line/pie) object onto a slide (live or inside a worktree).",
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
                x: {type: "number"},
                y: {type: "number"},
                width: {type: "number"},
                height: {type: "number"},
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
        description: "Add a mindmap node onto a CRDT Board unit (optionally auto-branching from parentId).",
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
        name: "office_sync_bindings",
        description:
            "Synchronize all live cross-unit {{sheetId!CellRef}} data bindings in Docs and Slides from live evaluated Sheet formula values (works live or inside a worktree).",
        inputSchema: {
            type: "object",
            properties: {
                unitId: {type: "string"},
                worktreeId: {type: "string"},
                dryRun: {type: "boolean"},
            },
        },
    },
    {
        name: "office_search",
        description: "Unified semantic search across all Docs, Sheets (formulas + evaluated values), and Slides (text, labels, notes).",
        inputSchema: {
            type: "object",
            required: ["query"],
            properties: {query: {type: "string"}, limit: {type: "number"}, worktreeId: {type: "string"}},
        },
    },
    {
        name: "office_context_pack",
        description: "Generate a token-efficient structured AI Context Pack summarizing every Doc, Sheet, Slide, binding, and lint state.",
        inputSchema: {type: "object", properties: {worktreeId: {type: "string"}}},
    },
    {
        name: "slide_generate_from_doc",
        description: "Automatically synthesize a clean, Lint-verified executive Slide Deck from a Docs unit (preserving live Sheet KPI bindings).",
        inputSchema: {
            type: "object",
            required: ["docUnitId", "slideUnitId"],
            properties: {
                docUnitId: {type: "string"},
                slideUnitId: {type: "string"},
                worktreeId: {type: "string"},
                replace: {type: "boolean"},
                theme: {type: "string", enum: ["clean-paper", "executive-navy", "warm-editorial", "tech-violet"]},
            },
        },
    },
    {
        name: "office_pivot",
        description: "Compute a live Pivot Summary (group-by SUM/AVERAGE/COUNT/MIN/MAX) over a Sheet unit.",
        inputSchema: {
            type: "object",
            required: ["unitId", "groupByCol", "valueCol"],
            properties: {
                unitId: {type: "string"},
                groupByCol: {type: "number"},
                valueCol: {type: "number"},
                worktreeId: {type: "string"},
            },
        },
    },
    {
        name: "office_batch",
        description: "Execute a multi-step AI Office macro pipeline in a single round-trip (array of {tool, arguments} steps).",
        inputSchema: {
            type: "object",
            required: ["steps"],
            properties: {
                steps: {
                    type: "array",
                    items: {
                        type: "object",
                        required: ["tool"],
                        properties: {tool: {type: "string"}, arguments: {type: "object"}},
                    },
                },
            },
        },
    },
    {
        name: "worktree_merge",
        description: "Merge a reviewed Worktree draft into live SSE-synced Docs, Sheets, and Slides (checks 3-way conflicts unless force=true).",
        inputSchema: {
            type: "object",
            required: ["worktreeId"],
            properties: {worktreeId: {type: "string"}, force: {type: "boolean"}},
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
    {
        name: "wiki_graph",
        description: "Inspect the Office Wiki knowledge graph: pages, parent hierarchy, outgoing [[wikilinks]], bidirectional backlinks, and broken links.",
        inputSchema: {type: "object", properties: {worktreeId: {type: "string"}}},
    },
    {
        name: "wiki_create_page",
        description: "Create a new Wiki page (DocUnit) with optional parent [[wikilink]] hierarchy, body text, and bullet items.",
        inputSchema: {
            type: "object",
            required: ["title"],
            properties: {
                unitId: {type: "string"},
                title: {type: "string"},
                parentTitle: {type: "string"},
                body: {type: "string"},
                bullets: {type: "array", items: {type: "string"}},
            },
        },
    },
    {
        name: "bases_list_records",
        description: "Read a SheetUnit as structured Bases tracker records (Grid, Kanban lanes, Timeline/Gantt start/end dates, owners, and statuses).",
        inputSchema: {
            type: "object",
            required: ["unitId"],
            properties: {unitId: {type: "string"}, worktreeId: {type: "string"}},
        },
    },
    {
        name: "bases_update_record",
        description: "Update a Bases tracker record by 1-based rowIndex (status, owner, startDate, endDate, title, or note).",
        inputSchema: {
            type: "object",
            required: ["unitId", "rowIndex"],
            properties: {
                unitId: {type: "string"},
                worktreeId: {type: "string"},
                rowIndex: {type: "number"},
                title: {type: "string"},
                status: {type: "string"},
                owner: {type: "string"},
                startDate: {type: "string"},
                endDate: {type: "string"},
                note: {type: "string"},
            },
        },
    },
    {
        name: "form_get",
        description: "Read a Form definition (fields, targetSheetId) and live response summary from its linked SheetUnit.",
        inputSchema: {
            type: "object",
            required: ["unitId"],
            properties: {unitId: {type: "string"}, worktreeId: {type: "string"}},
        },
    },
    {
        name: "form_configure",
        description: "Create or update a Form (title, description, targetSheetId, fields) linked to a SheetUnit for automatic response collection.",
        inputSchema: {
            type: "object",
            required: ["unitId"],
            properties: {
                unitId: {type: "string"},
                worktreeId: {type: "string"},
                title: {type: "string"},
                description: {type: "string"},
                targetSheetId: {type: "string"},
                submitLabel: {type: "string"},
                fields: {
                    type: "array",
                    items: {
                        type: "object",
                        required: ["id", "label", "type"],
                        properties: {
                            id: {type: "string"},
                            label: {type: "string"},
                            type: {type: "string", enum: ["text", "textarea", "number", "select", "checkbox", "date", "rating"]},
                            required: {type: "boolean"},
                            placeholder: {type: "string"},
                            options: {type: "array", items: {type: "string"}},
                            pattern: {type: "string"},
                            defaultValue: {type: "string"},
                            conditionFieldId: {type: "string"},
                            conditionOp: {type: "string", enum: ["equals", "not_equals", "lte", "gte", "contains"]},
                            conditionValue: {type: "string"},
                        },
                    },
                },
            },
        },
    },
    {
        name: "form_submit_response",
        description: "Submit a structured response to a Form, atomically appending a new row into its linked SheetUnit and syncing cross-unit bindings.",
        inputSchema: {
            type: "object",
            required: ["unitId", "answers"],
            properties: {
                unitId: {type: "string"},
                worktreeId: {type: "string"},
                answers: {type: "object"},
                timestamp: {type: "string"},
            },
        },
    },
    {
        name: "collab_claim_lease",
        description: "Claim a semantic region lease (e.g. 'section:2', 'block:3-5', 'range:B2:D10', 'slide:1') before editing so multiple agents never trample each other.",
        inputSchema: {
            type: "object",
            required: ["unitId", "scope", "actor", "intent"],
            properties: {
                unitId: {type: "string"},
                scope: {type: "string"},
                actor: {type: "string"},
                intent: {type: "string"},
                ttlMs: {type: "number"},
                color: {type: "string"},
            },
        },
    },
    {
        name: "collab_release_lease",
        description: "Release a held semantic region lease by leaseId or (unitId, actor, scope).",
        inputSchema: {
            type: "object",
            properties: {
                leaseId: {type: "string"},
                unitId: {type: "string"},
                actor: {type: "string"},
                scope: {type: "string"},
            },
        },
    },
    {
        name: "collab_list_leases",
        description: "List all active semantic region leases held by agents across the workspace or a specific unit.",
        inputSchema: {
            type: "object",
            properties: {unitId: {type: "string"}},
        },
    },
    {
        name: "collab_add_comment",
        description: "Leave an inline handoff comment thread on a document/sheet/slide with optional @agent mentions.",
        inputSchema: {
            type: "object",
            required: ["unitId", "target", "author", "body"],
            properties: {
                unitId: {type: "string"},
                target: {type: "string"},
                author: {type: "string"},
                body: {type: "string"},
            },
        },
    },
    {
        name: "collab_list_comments",
        description: "List inline handoff comment threads filterable by unitId, status ('open' | 'resolved'), or @mention target actor.",
        inputSchema: {
            type: "object",
            properties: {
                unitId: {type: "string"},
                status: {type: "string", enum: ["open", "resolved"]},
                mention: {type: "string"},
            },
        },
    },
    {
        name: "collab_resolve_comment",
        description: "Mark an inline handoff comment thread as resolved (optionally adding a final reply).",
        inputSchema: {
            type: "object",
            required: ["commentId", "resolvedBy"],
            properties: {
                commentId: {type: "string"},
                resolvedBy: {type: "string"},
                replyBody: {type: "string"},
            },
        },
    },
    {
        name: "collab_audit_log",
        description: "Inspect per-agent edit attribution timeline, or selectively roll back a single agent edit via rollbackEditId.",
        inputSchema: {
            type: "object",
            properties: {
                unitId: {type: "string"},
                actor: {type: "string"},
                rollbackEditId: {type: "string"},
            },
        },
    },
    {
        name: "db_get",
        description: "Read a native Relational Database (Bases v2) schema, columns, views, and typed records.",
        inputSchema: {
            type: "object",
            required: ["unitId"],
            properties: {unitId: {type: "string"}, worktreeId: {type: "string"}},
        },
    },
    {
        name: "db_add_column",
        description: "Add a typed column (text, number, select, multi_select, date, checkbox, person, url, rating) to a Database unit.",
        inputSchema: {
            type: "object",
            required: ["unitId", "name", "type"],
            properties: {
                unitId: {type: "string"},
                worktreeId: {type: "string"},
                id: {type: "string"},
                name: {type: "string"},
                type: {type: "string", enum: ["text", "number", "select", "multi_select", "date", "checkbox", "person", "url", "rating"]},
                options: {type: "array", items: {type: "string"}},
                width: {type: "number"},
                required: {type: "boolean"},
            },
        },
    },
    {
        name: "db_upsert_record",
        description: "Insert or update a typed record in a Database unit by optional record id.",
        inputSchema: {
            type: "object",
            required: ["unitId", "values"],
            properties: {
                unitId: {type: "string"},
                worktreeId: {type: "string"},
                id: {type: "string"},
                values: {type: "object"},
                updatedBy: {type: "string"},
            },
        },
    },
    {
        name: "db_query",
        description: "Query, filter (equals/contains/gt/lt), sort, and limit typed records in a Database unit.",
        inputSchema: {
            type: "object",
            required: ["unitId"],
            properties: {
                unitId: {type: "string"},
                worktreeId: {type: "string"},
                search: {type: "string"},
                where: {type: "array"},
                sortBy: {type: "object"},
                limit: {type: "number"},
            },
        },
    },
    {
        name: "notebook_get",
        description: "Read an Executable Notebook unit (markdown, SQL, and JS cells + cached outputs + live workspace data sources).",
        inputSchema: {
            type: "object",
            required: ["unitId"],
            properties: {unitId: {type: "string"}, worktreeId: {type: "string"}},
        },
    },
    {
        name: "notebook_add_cell",
        description: "Add a new Markdown, SQL (queries live Sheets/Databases), or sandboxed JS cell to a Notebook unit.",
        inputSchema: {
            type: "object",
            required: ["unitId", "type", "source"],
            properties: {
                unitId: {type: "string"},
                worktreeId: {type: "string"},
                id: {type: "string"},
                name: {type: "string"},
                type: {type: "string", enum: ["markdown", "sql", "js"]},
                source: {type: "string"},
            },
        },
    },
    {
        name: "notebook_run",
        description: "Execute one cell (by cellId/name) or all cells in a Notebook unit, persisting outputs for {{nb-id!cellName}} live bindings.",
        inputSchema: {
            type: "object",
            required: ["unitId"],
            properties: {
                unitId: {type: "string"},
                worktreeId: {type: "string"},
                cellId: {type: "string"},
            },
        },
    },
    {
        name: "project_list",
        description: "List workspace Projects (with status, owner, targetRelease, constitution, nonGoals, primarySpecId, and linked units).",
        inputSchema: {
            type: "object",
            properties: {
                status: {type: "string", enum: ["discovery", "planning", "in_progress", "launched", "archived"]},
                worktreeId: {type: "string"},
            },
        },
    },
    {
        name: "project_create",
        description: "Create a new workspace Project to group Specs, Sheets, Databases, Notebooks, Boards, Forms, and Slides, with optional Constitution guardrails and Non-Goals.",
        inputSchema: {
            type: "object",
            required: ["name"],
            properties: {
                id: {type: "string"},
                name: {type: "string"},
                key: {type: "string"},
                description: {type: "string"},
                owner: {type: "string"},
                targetRelease: {type: "string"},
                status: {type: "string", enum: ["discovery", "planning", "in_progress", "launched", "archived"]},
                color: {type: "string"},
                constitution: {
                    type: "array",
                    items: {type: "string"},
                    description: "Non-negotiable project guardrails/rules (Constitution).",
                },
                nonGoals: {
                    type: "array",
                    items: {type: "string"},
                    description: "Explicitly out-of-scope Non-Goals for this project.",
                },
                worktreeId: {type: "string"},
            },
        },
    },
    {
        name: "spec_get",
        description: "Read a Spec Studio unit (header, sections, requirements, embeds, decisions, signoffs) along with readiness lint report and traceability graph.",
        inputSchema: {
            type: "object",
            required: ["unitId"],
            properties: {
                unitId: {type: "string"},
                worktreeId: {type: "string"},
            },
        },
    },
    {
        name: "spec_create_from_template",
        description: "Create or initialize a Spec Studio document from a standardized template (prd, ux_spec, rfc, proposal, gtm, brief, postmortem, custom).",
        inputSchema: {
            type: "object",
            required: ["templateKind", "title"],
            properties: {
                unitId: {type: "string"},
                projectId: {type: "string"},
                templateKind: {type: "string", enum: ["prd", "ux_spec", "rfc", "proposal", "gtm", "brief", "postmortem", "custom"]},
                title: {type: "string"},
                owner: {type: "string"},
                targetRelease: {type: "string"},
                worktreeId: {type: "string"},
            },
        },
    },
    {
        name: "spec_upsert_requirement",
        description: "Insert or update a structured Requirement (REQ-xxx) with user story, priority, status, acceptance criteria, KPI ref, and evidence URL.",
        inputSchema: {
            type: "object",
            required: ["unitId", "title"],
            properties: {
                unitId: {type: "string"},
                reqId: {type: "string"},
                sectionId: {type: "string"},
                title: {type: "string"},
                userStory: {type: "string"},
                priority: {type: "string", enum: ["P0", "P1", "P2"]},
                status: {type: "string", enum: ["draft", "ready", "in_progress", "implemented", "verified", "cut"]},
                acceptanceCriteria: {
                    type: "array",
                    description: "Array of {id?, text, done?} acceptance criteria items (or plain strings).",
                },
                linkedKpiRef: {type: "string"},
                evidenceUrl: {type: "string"},
                owner: {type: "string"},
                worktreeId: {type: "string"},
            },
        },
    },
    {
        name: "spec_link_artifact",
        description: "Embed and link a companion workspace artifact (sheet, database, notebook, slide, board, form, doc) inside a Spec Studio document.",
        inputSchema: {
            type: "object",
            required: ["unitId", "targetKind", "targetUnitId"],
            properties: {
                unitId: {type: "string"},
                sectionId: {type: "string"},
                targetKind: {type: "string", enum: ["sheet", "database", "notebook", "slide", "board", "form", "doc"]},
                targetUnitId: {type: "string"},
                viewMode: {
                    type: "string",
                    enum: ["summary", "kpi_card", "range_table", "kanban", "table", "timeline", "chart", "strip", "svg"],
                },
                title: {type: "string"},
                caption: {type: "string"},
                config: {type: "object"},
                worktreeId: {type: "string"},
            },
        },
    },
    {
        name: "spec_lint",
        description: "Run the deterministic 0-100 Spec readiness linter across Structure, Metrics, Requirements, Traceability, and Governance (including stale sign-off detection).",
        inputSchema: {
            type: "object",
            required: ["unitId"],
            properties: {
                unitId: {type: "string"},
                worktreeId: {type: "string"},
            },
        },
    },
    {
        name: "spec_signoff",
        description: "Record or update a role-based governance sign-off (PM, Design, Eng, QA, Security, Finance, Marketing, Exec) stamped with the current CRDT revision.",
        inputSchema: {
            type: "object",
            required: ["unitId", "role", "status"],
            properties: {
                unitId: {type: "string"},
                role: {type: "string", enum: ["PM", "Design", "Eng", "QA", "Security", "Finance", "Marketing", "Exec"]},
                reviewer: {type: "string"},
                status: {type: "string", enum: ["pending", "approved", "changes_requested", "waived"]},
                required: {type: "boolean"},
                comment: {type: "string"},
                worktreeId: {type: "string"},
            },
        },
    },
    {
        name: "spec_sync_to_database",
        description: "Bidirectionally synchronize Spec requirements (REQ-xxx) with an execution roadmap Database unit.",
        inputSchema: {
            type: "object",
            required: ["unitId"],
            properties: {
                unitId: {type: "string"},
                dbUnitId: {type: "string"},
                worktreeId: {type: "string"},
            },
        },
    },
    {
        name: "spec_generate_deck",
        description: "Synthesize an executive Slide deck directly from a Spec Studio document (Cover, Problem & KPIs, Core Requirements, Decisions & Sign-offs).",
        inputSchema: {
            type: "object",
            required: ["unitId"],
            properties: {
                unitId: {type: "string"},
                slideUnitId: {type: "string"},
                replace: {type: "boolean"},
                worktreeId: {type: "string"},
            },
        },
    },
    {
        name: "spec_clarify",
        description: "List prioritized Spec Studio clarification questions (ambiguity, missing sections/AC/KPI/sign-offs) or submit an answer to resolve a question and improve Readiness Score.",
        inputSchema: {
            type: "object",
            required: ["unitId"],
            properties: {
                unitId: {type: "string"},
                questionId: {type: "string"},
                answer: {type: "string"},
                targetId: {type: "string"},
                term: {type: "string"},
                worktreeId: {type: "string"},
            },
        },
    },
    {
        name: "spec_generate_flow_board",
        description: "Generate a left-to-right CRDT Whiteboard Flow Diagram from a Spec's user flows/scenarios/requirements, auto-layout nodes/edges, and embed its SVG snapshot back into the Spec.",
        inputSchema: {
            type: "object",
            required: ["unitId"],
            properties: {
                unitId: {type: "string"},
                boardUnitId: {type: "string"},
                title: {type: "string"},
                embedInSectionId: {type: "string"},
                worktreeId: {type: "string"},
            },
        },
    },
    {
        name: "spec_agent_bundle",
        description: "Build a structured SDD AI Agent Implementation Bundle (Markdown + JSON) for a single Spec (unitId) or an aggregated Project Context Bundle across all Specs and linked 6-App assets (projectId).",
        inputSchema: {
            type: "object",
            properties: {
                unitId: {type: "string"},
                projectId: {type: "string"},
                includeMcpInstructions: {type: "boolean"},
                worktreeId: {type: "string"},
            },
        },
    },
    {
        name: "workflow_get",
        description: "Read a collaborative Node Workflow / Pipeline unit (header, DAG nodes, edges, topological order, lint report, and pipeline YAML).",
        inputSchema: {type: "object", required: ["unitId"], properties: {unitId: {type: "string"}, worktreeId: {type: "string"}}},
    },
    {
        name: "workflow_add_node",
        description: "Add or update a node in a collaborative Workflow / Pipeline DAG unit.",
        inputSchema: {
            type: "object",
            required: ["unitId", "type", "label"],
            properties: {
                unitId: {type: "string"},
                id: {type: "string"},
                type: {type: "string", enum: ["trigger", "action", "condition", "transform", "ai_agent", "deploy"]},
                label: {type: "string"},
                x: {type: "number"},
                y: {type: "number"},
                config: {type: "object"},
                secretRef: {type: "string"},
                worktreeId: {type: "string"},
            },
        },
    },
    {
        name: "workflow_connect",
        description: "Connect two nodes in a collaborative Workflow / Pipeline DAG unit with an edge.",
        inputSchema: {
            type: "object",
            required: ["unitId", "fromNodeId", "toNodeId"],
            properties: {
                unitId: {type: "string"},
                id: {type: "string"},
                fromNodeId: {type: "string"},
                toNodeId: {type: "string"},
                fromPort: {type: "string"},
                toPort: {type: "string"},
                conditionLabel: {type: "string"},
                worktreeId: {type: "string"},
            },
        },
    },
    {
        name: "flags_get",
        description: "Read a collaborative Feature Flags unit (environments, flag entries, rollout percentages, targeting rules, and lint report).",
        inputSchema: {type: "object", required: ["unitId"], properties: {unitId: {type: "string"}, worktreeId: {type: "string"}}},
    },
    {
        name: "flags_upsert",
        description: "Create or update a Feature Flag entry (enabled, rolloutPct, targeting rules, per-environment overrides, owner).",
        inputSchema: {
            type: "object",
            required: ["unitId", "key"],
            properties: {
                unitId: {type: "string"},
                id: {type: "string"},
                key: {type: "string"},
                description: {type: "string"},
                enabled: {type: "boolean"},
                rolloutPct: {type: "number"},
                targeting: {type: "array"},
                envOverrides: {type: "object"},
                owner: {type: "string"},
                worktreeId: {type: "string"},
            },
        },
    },
    {
        name: "flags_evaluate",
        description: "Deterministically evaluate a Feature Flag for a given environment, userId, and attributes using FNV-1a bucket hashing.",
        inputSchema: {
            type: "object",
            required: ["unitId", "key"],
            properties: {
                unitId: {type: "string"},
                key: {type: "string"},
                env: {type: "string"},
                userId: {type: "string"},
                attributes: {type: "object"},
                worktreeId: {type: "string"},
            },
        },
    },
    {
        name: "api_get",
        description: "Read a collaborative OpenAPI 3.1 API Spec unit (header, endpoints, component schemas, lint report, and OpenAPI 3.1.0 JSON).",
        inputSchema: {type: "object", required: ["unitId"], properties: {unitId: {type: "string"}, worktreeId: {type: "string"}}},
    },
    {
        name: "api_upsert_endpoint",
        description: "Create or update an HTTP API endpoint (method, path, summary, auth scheme, request/response schemas) in an API Spec unit.",
        inputSchema: {
            type: "object",
            required: ["unitId", "method", "path"],
            properties: {
                unitId: {type: "string"},
                id: {type: "string"},
                method: {type: "string", enum: ["GET", "POST", "PUT", "PATCH", "DELETE"]},
                path: {type: "string"},
                summary: {type: "string"},
                auth: {type: "string", enum: ["none", "bearer", "apiKey", "oauth2"]},
                requestSchema: {type: "object"},
                responseSchema: {type: "object"},
                deprecated: {type: "boolean"},
                worktreeId: {type: "string"},
            },
        },
    },
    {
        name: "api_upsert_schema",
        description: "Create or update a reusable component schema in an OpenAPI 3.1 API Spec unit.",
        inputSchema: {
            type: "object",
            required: ["unitId", "name", "fields"],
            properties: {
                unitId: {type: "string"},
                id: {type: "string"},
                name: {type: "string"},
                fields: {type: "array"},
                worktreeId: {type: "string"},
            },
        },
    },
    {
        name: "timeline_get",
        description: "Read a collaborative multi-track Video/Audio/Subtitle Timeline unit (tracks, clips, markers, totalDurationMs, lint, and SRT subtitles).",
        inputSchema: {type: "object", required: ["unitId"], properties: {unitId: {type: "string"}, worktreeId: {type: "string"}}},
    },
    {
        name: "timeline_add_clip",
        description: "Add or update a clip on a collaborative Timeline track.",
        inputSchema: {
            type: "object",
            required: ["unitId", "trackId", "label", "startMs", "durationMs"],
            properties: {
                unitId: {type: "string"},
                id: {type: "string"},
                trackId: {type: "string"},
                trackKind: {type: "string", enum: ["video", "audio", "subtitle", "overlay"]},
                label: {type: "string"},
                startMs: {type: "number"},
                durationMs: {type: "number"},
                text: {type: "string"},
                sourceUrl: {type: "string"},
                color: {type: "string"},
                worktreeId: {type: "string"},
            },
        },
    },
    {
        name: "timeline_add_marker",
        description: "Add or update a playhead marker/annotation on a collaborative Timeline unit.",
        inputSchema: {
            type: "object",
            required: ["unitId", "timeMs", "label"],
            properties: {unitId: {type: "string"}, id: {type: "string"}, timeMs: {type: "number"}, label: {type: "string"}, note: {type: "string"}, color: {type: "string"}, worktreeId: {type: "string"}},
        },
    },
    {
        name: "diagram_get",
        description: "Read a collaborative Diagram unit (architecture/flowchart/sequence/erd nodes, edges, lint, and Mermaid syntax).",
        inputSchema: {type: "object", required: ["unitId"], properties: {unitId: {type: "string"}, worktreeId: {type: "string"}}},
    },
    {
        name: "diagram_add_node",
        description: "Add or update a node in a collaborative Diagram unit.",
        inputSchema: {
            type: "object",
            required: ["unitId", "label"],
            properties: {unitId: {type: "string"}, id: {type: "string"}, label: {type: "string"}, shape: {type: "string", enum: ["box", "rounded", "diamond", "cylinder", "actor", "service"]}, group: {type: "string"}, x: {type: "number"}, y: {type: "number"}, worktreeId: {type: "string"}},
        },
    },
    {
        name: "diagram_connect",
        description: "Connect two nodes in a collaborative Diagram unit and return updated Mermaid syntax.",
        inputSchema: {
            type: "object",
            required: ["unitId", "fromNodeId", "toNodeId"],
            properties: {unitId: {type: "string"}, id: {type: "string"}, fromNodeId: {type: "string"}, toNodeId: {type: "string"}, label: {type: "string"}, style: {type: "string", enum: ["solid", "dashed", "bidirectional"]}, worktreeId: {type: "string"}},
        },
    },
    {
        name: "dashboard_get",
        description: "Read a collaborative Real-Time KPI/Analytics Dashboard unit with live Sheet binding resolution and lint report.",
        inputSchema: {type: "object", required: ["unitId"], properties: {unitId: {type: "string"}, worktreeId: {type: "string"}}},
    },
    {
        name: "dashboard_upsert_widget",
        description: "Create or update a KPI, bar_chart, line_chart, table, or status widget on a collaborative Dashboard unit.",
        inputSchema: {
            type: "object",
            required: ["unitId", "kind", "title"],
            properties: {unitId: {type: "string"}, id: {type: "string"}, kind: {type: "string", enum: ["kpi", "bar_chart", "line_chart", "table", "status"]}, title: {type: "string"}, colSpan: {type: "number"}, value: {type: "string"}, delta: {type: "string"}, sourceUnitId: {type: "string"}, sourceRef: {type: "string"}, data: {type: "array"}, statusTone: {type: "string", enum: ["ok", "warn", "danger", "neutral"]}, worktreeId: {type: "string"}},
        },
    },
    {
        name: "dashboard_remove_widget",
        description: "Remove a widget by widgetId from a collaborative Dashboard unit.",
        inputSchema: {type: "object", required: ["unitId", "widgetId"], properties: {unitId: {type: "string"}, widgetId: {type: "string"}, worktreeId: {type: "string"}}},
    },
    {
        name: "design_get",
        description: "Read a collaborative UI Design Canvas unit (frames, layers, design tokens, CSS tokens, SVG, and lint report).",
        inputSchema: {type: "object", required: ["unitId"], properties: {unitId: {type: "string"}, worktreeId: {type: "string"}}},
    },
    {
        name: "design_add_frame",
        description: "Add or update an artboard frame on a collaborative Design Canvas unit.",
        inputSchema: {
            type: "object",
            required: ["unitId", "name"],
            properties: {unitId: {type: "string"}, id: {type: "string"}, name: {type: "string"}, x: {type: "number"}, y: {type: "number"}, width: {type: "number"}, height: {type: "number"}, background: {type: "string"}, worktreeId: {type: "string"}},
        },
    },
    {
        name: "design_add_layer",
        description: "Add or update a UI layer (rect, text, button, image, card, input) inside a frame on a collaborative Design Canvas unit.",
        inputSchema: {
            type: "object",
            required: ["unitId", "frameId", "name"],
            properties: {unitId: {type: "string"}, id: {type: "string"}, frameId: {type: "string"}, kind: {type: "string", enum: ["rect", "text", "button", "image", "card", "input"]}, name: {type: "string"}, x: {type: "number"}, y: {type: "number"}, width: {type: "number"}, height: {type: "number"}, fill: {type: "string"}, text: {type: "string"}, radius: {type: "number"}, worktreeId: {type: "string"}},
        },
    },
    {
        name: "issue_get",
        description: "Read a collaborative Issue Tracker unit (sprints, Kanban issues, lint report, and Markdown table).",
        inputSchema: {type: "object", required: ["unitId"], properties: {unitId: {type: "string"}, worktreeId: {type: "string"}}},
    },
    {
        name: "issue_upsert",
        description: "Create or update an Issue item (title, status, priority, assignee, sprintId, labels, points, blockedBy) in an Issue Tracker unit.",
        inputSchema: {
            type: "object",
            required: ["unitId", "title"],
            properties: {unitId: {type: "string"}, id: {type: "string"}, key: {type: "string"}, title: {type: "string"}, status: {type: "string", enum: ["backlog", "todo", "in_progress", "in_review", "done"]}, priority: {type: "string", enum: ["urgent", "high", "medium", "low"]}, assignee: {type: "string"}, sprintId: {type: "string"}, labels: {type: "array", items: {type: "string"}}, points: {type: "number"}, blockedBy: {type: "string"}, description: {type: "string"}, worktreeId: {type: "string"}},
        },
    },
    {
        name: "issue_move_status",
        description: "Move an Issue item to a new Kanban status (backlog, todo, in_progress, in_review, done).",
        inputSchema: {
            type: "object",
            required: ["unitId", "issueId", "status"],
            properties: {unitId: {type: "string"}, issueId: {type: "string"}, status: {type: "string", enum: ["backlog", "todo", "in_progress", "in_review", "done"]}, worktreeId: {type: "string"}},
        },
    },
    {
        name: "schedule_get",
        description: "Read a collaborative Schedule unit (calendar events, Gantt tasks, milestones, ICS export, and lint report).",
        inputSchema: {type: "object", required: ["unitId"], properties: {unitId: {type: "string"}, worktreeId: {type: "string"}}},
    },
    {
        name: "schedule_upsert_item",
        description: "Create or update a Calendar Event, Gantt Task, or Milestone on a collaborative Schedule unit.",
        inputSchema: {
            type: "object",
            required: ["unitId", "title", "startDate"],
            properties: {unitId: {type: "string"}, id: {type: "string"}, title: {type: "string"}, kind: {type: "string", enum: ["event", "task", "milestone"]}, startDate: {type: "string"}, endDate: {type: "string"}, owner: {type: "string"}, track: {type: "string"}, color: {type: "string"}, progress: {type: "number"}, dependsOn: {type: "string"}, notes: {type: "string"}, worktreeId: {type: "string"}},
        },
    },
    {
        name: "schedule_remove_item",
        description: "Remove a schedule item by itemId from a collaborative Schedule unit.",
        inputSchema: {type: "object", required: ["unitId", "itemId"], properties: {unitId: {type: "string"}, itemId: {type: "string"}, worktreeId: {type: "string"}}},
    },
    ...AUTOMATION_MCP_TOOLS,
];

export const HTTP_MCP_TOOL_NAMES: readonly string[] = SEMANTIC_MCP_TOOLS.map(t => t.name);

export interface SnapshotWorkspaceScope {
    docIds?: string[];
    sheetIds?: string[];
    includeProjects?: boolean;
}

export interface McpSnapshotMetrics {
    fullSnapshots: number;
    scopedSnapshots: number;
    unitsCloned: number;
    unitsSkipped: number;
}

/**
 * Full AI-First Office Harness MCP JSON-RPC 2.0 + Worktree Bridge over live DocHub & StructuralSheet stores.
 */
export class OfficeMcpBridge {
    private readonly docs: DurableHubStore;
    private readonly sheets: DurableSheetStore;
    private readonly collab: DurableCollabStore;
    private readonly governance?: McpGovernanceHooks;
    private readonly actorSeq = new Map<string, number>();
    private readonly worktrees = new Map<string, OfficeWorktree>();
    private readonly automationRules: AutomationRule[] = [];
    private readonly automationLogs: AutomationRunLog[] = [];
    private readonly snapshotMetrics: McpSnapshotMetrics = {
        fullSnapshots: 0,
        scopedSnapshots: 0,
        unitsCloned: 0,
        unitsSkipped: 0,
    };
    readonly proposals = new ProposalManager();

    getSnapshotMetrics(): McpSnapshotMetrics {
        return {...this.snapshotMetrics};
    }

    constructor(
        docs: DurableHubStore,
        sheets: DurableSheetStore,
        collab?: DurableCollabStore,
        options?: OfficeMcpBridgeOptions,
    ) {
        this.docs = docs;
        this.sheets = sheets;
        this.collab = collab ?? new DurableCollabStore(null);
        this.governance = options?.governance;
    }

    private inferDocKind(docId: string, rootType?: string): Exclude<OfficeUnitKind, "sheet"> {
        if (rootType === "office-deck") return "slide";
        if (rootType === "office-form") return "form";
        if (rootType === "office-database") return "database";
        if (rootType === "office-notebook") return "notebook";
        if (rootType === "office-spec") return "spec";
        if (rootType === "office-workflow") return "workflow";
        if (rootType === "office-flags") return "flags";
        if (rootType === "office-api-spec") return "api";
        if (rootType === "office-timeline") return "timeline";
        if (rootType === "office-diagram") return "diagram";
        if (rootType === "office-dashboard") return "dashboard";
        if (rootType === "office-design") return "design";
        if (rootType === "office-issue") return "issue";
        if (rootType === "office-schedule") return "schedule";
        if (rootType === "office-doc") return "doc";
        if (docId.startsWith("slide-")) return "slide";
        if (docId.startsWith("form-")) return "form";
        if (docId.startsWith("db-")) return "database";
        if (docId.startsWith("nb-") || docId.startsWith("notebook-")) return "notebook";
        if (docId.startsWith("spec-")) return "spec";
        if (docId.startsWith("wf-") || docId.startsWith("workflow-")) return "workflow";
        if (docId.startsWith("flags-") || docId.startsWith("flag-")) return "flags";
        if (docId.startsWith("api-")) return "api";
        if (docId.startsWith("tl-") || docId.startsWith("timeline-")) return "timeline";
        if (docId.startsWith("diag-") || docId.startsWith("diagram-")) return "diagram";
        if (docId.startsWith("dash-") || docId.startsWith("dashboard-")) return "dashboard";
        if (docId.startsWith("des-") || docId.startsWith("design-")) return "design";
        if (docId.startsWith("iss-") || docId.startsWith("issue-")) return "issue";
        if (docId.startsWith("sch-") || docId.startsWith("schedule-")) return "schedule";
        if (docId.startsWith("board-")) return "board";
        return "doc";
    }

    private withMetaClient<T>(
        fn: (client: Client) => T,
        options: {createIfMissing?: boolean} = {},
    ): T | null {
        if (!options.createIfMissing && !this.docs.listDocIds().includes("__workspace_meta__")) {
            return null;
        }
        const metaHub = this.docs.getOrCreate("__workspace_meta__");
        const deliverRef: {current: ((event: ServerEvent) => void) | null} = {current: null};
        const transport: Transport = {
            subscribe(_since, onEvent) {
                deliverRef.current = onEvent;
                onEvent(structuredClone(metaHub.hello(0)));
                return () => {
                    deliverRef.current = null;
                };
            },
            send() {
                return new Promise<void>(() => {});
            },
            sendPresence() {},
        };
        const client = new Client({
            schema: WORKSPACE_META_SCHEMA,
            actor: "antigravity-mcp-meta",
            transport,
        });
        client.connect();
        try {
            const result = fn(client);
            const pending = [...(client.sync?.pending ?? [])];
            for (const change of pending) {
                const env = metaHub.submit(structuredClone(change));
                if (env && deliverRef.current) {
                    deliverRef.current({type: "change", envelope: structuredClone(env)});
                }
            }
            return result;
        } finally {
            client.clearHistory();
            client.disconnect();
            client.dispose();
        }
    }

    private readServerProjects(status?: ProjectStatus): ProjectRecord[] {
        const result = this.withMetaClient(
            client => {
                const rawProjects = client.data.root.get("projects");
                if (!rawProjects || typeof rawProjects !== "object" || !("entries" in rawProjects)) {
                    return [] as ProjectRecord[];
                }
                const map = rawProjects as SharedMap;
                const out: ProjectRecord[] = [];
                for (const [, raw] of map.entries()) {
                    if (typeof raw !== "string") continue;
                    try {
                        const rec = JSON.parse(raw) as ProjectRecord;
                        if (!status || rec.status === status) out.push(rec);
                    } catch {
                        // Ignore malformed project record
                    }
                }
                return out.sort((a, b) => (a.createdAt ?? "").localeCompare(b.createdAt ?? ""));
            },
            {createIfMissing: false},
        );
        return result ?? [];
    }

    private upsertServerProject(record: ProjectRecord): void {
        this.withMetaClient(
            client => {
                let projects = client.data.root.get("projects");
                if (!projects || typeof projects !== "object" || !("set" in projects)) {
                    projects = client.data.createMap();
                    client.data.root.set("projects", projects);
                }
                (projects as SharedMap).set(record.id, JSON.stringify(record));
            },
            {createIfMissing: true},
        );
    }

    private syncWorkspaceProjectToMeta(ws: Workspace, projectId?: string): void {
        const pid = projectId?.trim();
        if (!pid) return;
        const proj = ws.getProject(pid);
        if (proj) {
            this.upsertServerProject(proj);
        }
    }

    /**
     * Materializes a temporary shadow Workspace from live server DocHubs and Sheets.
     * When `scope` is provided, performs O(1) lazy unit-scoped cloning of only the requested doc/sheet IDs
     * instead of cloning every unit in the workspace.
     */
    private snapshotServerWorkspace(
        actor = "mcp-snapshot",
        scope?: SnapshotWorkspaceScope,
    ): Workspace {
        const ws = new Workspace({actor});
        const allDocIds = this.docs.listDocIds().filter(id => id !== "__workspace_meta__");
        const allSheetIds = this.sheets.listSheetIds();
        const totalAvailable = allDocIds.length + allSheetIds.length;

        const targetDocIds = scope
            ? (scope.docIds ?? []).filter(id => id !== "__workspace_meta__" && allDocIds.includes(id))
            : allDocIds;
        const targetSheetIds = scope
            ? (scope.sheetIds ?? []).filter(id => allSheetIds.includes(id))
            : allSheetIds;

        const clonedCount = targetDocIds.length + targetSheetIds.length;
        if (scope) {
            this.snapshotMetrics.scopedSnapshots += 1;
            this.snapshotMetrics.unitsCloned += clonedCount;
            this.snapshotMetrics.unitsSkipped += Math.max(0, totalAvailable - clonedCount);
        } else {
            this.snapshotMetrics.fullSnapshots += 1;
            this.snapshotMetrics.unitsCloned += clonedCount;
        }

        for (const docId of targetDocIds) {
            const hub = this.docs.getOrCreate(docId);
            const json = hub.doc.toJSON();
            const kind = this.inferDocKind(docId, json.type);
            const u = ws.createUnit({id: docId, kind, title: docId}) as DocUnit;
            const children = structuredClone(json.children ?? []);
            if (children.length > 0) {
                const curLen = u.readModel().children?.length ?? 0;
                u.edit([
                    {op: "insert", at: [0], content: children},
                    ...(curLen > 0 ? [{op: "delete" as const, at: [children.length], count: curLen}] : []),
                ]);
            }
        }
        for (const sheetId of targetSheetIds) {
            const room = this.sheets.getOrCreate(sheetId);
            const u = ws.createUnit({id: sheetId, kind: "sheet", title: sheetId}) as SheetUnit;
            const entries = room.sheet.getRange({row: 0, column: 0, rowCount: 200, columnCount: 52, limit: 10_000});
            for (const e of entries) u.setCell(e.row, e.column, {...e.cell});
        }
        if (!scope || scope.includeProjects) {
            for (const proj of this.readServerProjects()) {
                ws.createProject(proj);
            }
        }
        return ws;
    }

    private commitDocChildrenToHub(
        unitId: string,
        children: unknown[],
        actor: string,
        requestedSchemaVersion?: string,
    ): number {
        const hub = this.docs.getOrCreate(unitId, requestedSchemaVersion);
        const seqKey = `${unitId}:${actor}`;
        const seq = (this.actorSeq.get(seqKey) ?? 0) + 1;
        this.actorSeq.set(seqKey, seq);
        const detached = Doc.fromSnapshot(actor, hub.doc.snapshot(), hub.doc.schema);
        const liveCount = detached.toJSON().children?.length ?? 0;
        const edits: EditOp[] = [
            ...(children.length > 0 ? [{op: "insert" as const, at: [0], content: structuredClone(children) as never}] : []),
            ...(liveCount > 0 ? [{op: "delete" as const, at: [children.length], count: liveCount}] : []),
        ];
        const {ops} = detached.edit(edits);
        const env = hub.submit({actor, seq, ops});
        return env?.serverSeq ?? hub.serverSeq;
    }

    private syncSheetUnitToStore(sheetId: string, sheetUnit: SheetUnit): number {
        const room = this.sheets.getOrCreate(sheetId);
        const entries = sheetUnit.readRange({
            row: 0,
            column: 0,
            rowCount: Math.max(200, sheetUnit.rows),
            columnCount: Math.max(52, sheetUnit.columns),
            limit: 50_000,
        });
        const ops = [];
        for (const e of entries) {
            ops.push(...room.sheet.setCell(e.row, e.column, {...e.cell} as SparseCellPatch));
        }
        if (ops.length > 0) this.sheets.submitOps(sheetId, ops);
        return ops.length;
    }

    /**
     * Atomically validates and appends a Form submission row directly into DurableSheetStore.
     * Shared by HTTP `POST /api/forms/:id/submit` and MCP `form_submit_response`.
     */
    submitFormResponse(
        unitId: string,
        answers: Record<string, string | number | boolean | null | undefined>,
        options: {timestamp?: string} = {},
    ): {
        unitId: string;
        rowIndex: number;
        targetSheetId: string;
        timestamp: string;
        syncedBindings: number;
    } {
        const snapWs = this.snapshotServerWorkspace("form_submit");
        try {
            const sdk = createOffice(snapWs);
            const form = sdk.form(unitId);
            const spec = form.getSpec();
            const result = form.submitResponse(answers, options);
            const targetSheet = snapWs.requireSheetUnit(result.targetSheetId);
            const room = this.sheets.getOrCreate(result.targetSheetId);
            const ops = [];
            const colCount = spec.fields.length + 1;
            for (let c = 0; c < colCount; c++) {
                const hdrCell = targetSheet.getCell(0, c);
                ops.push(...room.sheet.setCell(0, c, {...hdrCell} as SparseCellPatch));
                const rowCell = targetSheet.getCell(result.rowIndex, c);
                ops.push(...room.sheet.setCell(result.rowIndex, c, {...rowCell} as SparseCellPatch));
            }
            if (ops.length > 0) {
                this.sheets.submitOps(result.targetSheetId, ops);
            }
            if (result.syncedBindings > 0) {
                const bindings = sdk.listBindings();
                const touched = new Set(bindings.bindings.map(b => b.targetUnitId));
                for (const uid of touched) {
                    const u = snapWs.openUnit(uid);
                    if (u instanceof DocUnit) {
                        this.commitDocChildrenToHub(uid, u.readModel().children ?? [], "form_submit", u.schemaVersion);
                    }
                }
            }
            return {unitId, ...result};
        } finally {
            snapWs.dispose({discardHistory: true});
        }
    }

    buildWorktreeReviewUrl(worktreeId: string): string {
        const wsId = this.governance?.workspaceId;
        const params = new URLSearchParams();
        if (wsId && wsId !== "default") params.set("ws", wsId);
        params.set("worktree", worktreeId);
        const rel = `/?${params.toString()}`;
        const publicOrigin = process.env.OFFICE_PUBLIC_URL?.trim().replace(/\/+$/, "");
        return publicOrigin ? `${publicOrigin}${rel}` : rel;
    }

    listWorktrees(): Array<WorktreeDiffReport & {reviewUrl: string}> {
        return [...this.worktrees.values()].map(wt => ({
            ...wt.diff(),
            reviewUrl: this.buildWorktreeReviewUrl(wt.id),
        }));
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
        const isSheet = this.sheets.listSheetIds().includes(unitId);
        const inferredKind = isSheet ? "sheet" : this.inferDocKind(unitId);
        // Units that may embed live Sheet cell bindings need sheets loaded, but never need unrelated docs
        const needsSheets =
            isSheet || inferredKind === "doc" || inferredKind === "slide" || inferredKind === "dashboard";
        const scope: SnapshotWorkspaceScope = isSheet
            ? {docIds: [], sheetIds: [unitId]}
            : {
                  docIds: [unitId],
                  sheetIds: needsSheets ? this.sheets.listSheetIds() : [],
              };
        const snapWs = this.snapshotServerWorkspace("preview-runner", scope);
        try {
            return createOffice(snapWs).renderPreview(unitId, options);
        } finally {
            snapWs.dispose({discardHistory: true});
        }
    }

    mergeWorktree(worktreeId: string, options: {force?: boolean} = {}): {mergedUnits: string[]; worktreeId: string} {
        const wt = this.worktrees.get(worktreeId);
        if (!wt) throw new Error(`Worktree not found: ${worktreeId}`);

        const emptyCellClearPatch: SparseCellPatch = {
            value: null,
            formula: "",
            bold: false,
            italic: false,
            fill: "",
            textColor: "",
            numberFormat: "",
            align: "",
            condFormat: "",
            note: "",
            mergeRows: 1,
            mergeCols: 1,
            mergedBy: "",
        };

        const isCellEmpty = (cell: Record<string, unknown>): boolean => {
            const hasFormula = typeof cell.formula === "string" && cell.formula.trim().length > 0;
            const hasValue = cell.value !== null && cell.value !== undefined && cell.value !== "";
            const hasStyle =
                Boolean(cell.bold) ||
                Boolean(cell.italic) ||
                Boolean(cell.fill) ||
                Boolean(cell.textColor) ||
                Boolean(cell.numberFormat) ||
                Boolean(cell.condFormat) ||
                Boolean(cell.note);
            return !hasFormula && !hasValue && !hasStyle;
        };

        const liveSnap = this.snapshotServerWorkspace("merge-check");
        try {
            const {mergedUnits} = wt.mergeInto(liveSnap, {force: options.force});

            for (const unitId of mergedUnits) {
                const mergedUnit = liveSnap.openUnit(unitId);
                if (mergedUnit instanceof SheetUnit) {
                    const room = this.sheets.getOrCreate(unitId);
                    const rowCount = Math.max(200, mergedUnit.rows, room.sheet.rows);
                    const columnCount = Math.max(52, mergedUnit.columns, room.sheet.columns);
                    const liveEntries = room.sheet.getRange({row: 0, column: 0, rowCount, columnCount, limit: 50_000});
                    const mergedEntries = mergedUnit.readRange({row: 0, column: 0, rowCount, columnCount, limit: 50_000});
                    const mergedKeys = new Set<string>();
                    const ops = [];
                    for (const e of mergedEntries) {
                        if (isCellEmpty(e.cell)) continue;
                        mergedKeys.add(`${e.row}:${e.column}`);
                        ops.push(
                            ...room.sheet.setCell(e.row, e.column, {
                                value: null,
                                formula: "",
                                ...e.cell,
                            } as SparseCellPatch),
                        );
                    }
                    for (const e of liveEntries) {
                        if (!mergedKeys.has(`${e.row}:${e.column}`)) {
                            ops.push(...room.sheet.setCell(e.row, e.column, {...emptyCellClearPatch}));
                        }
                    }
                    if (ops.length > 0) this.sheets.submitOps(unitId, ops);
                } else if (mergedUnit instanceof DocUnit) {
                    const children = mergedUnit.readModel().children ?? [];
                    this.commitDocChildrenToHub(unitId, children, wt.author, mergedUnit.schemaVersion);
                }
            }

            this.worktrees.delete(worktreeId);
            return {worktreeId, mergedUnits};
        } finally {
            liveSnap.dispose({discardHistory: true});
        }
    }

    discardWorktree(worktreeId: string): {discarded: boolean; worktreeId: string} {
        const wt = this.worktrees.get(worktreeId);
        if (!wt) throw new Error(`Worktree not found: ${worktreeId}`);
        wt.discard();
        this.worktrees.delete(worktreeId);
        return {worktreeId, discarded: true};
    }

    handle(req: JsonRpcRequest, options?: {toolset?: string; actor?: string}): JsonRpcResponse {
        const id = req.id ?? null;
        const requestActor =
            options?.actor && options.actor.trim() && options.actor !== "anonymous"
                ? options.actor.trim()
                : "antigravity-mcp";
        if (req.method === "initialize") {
            return {
                jsonrpc: "2.0",
                id,
                result: {
                    protocolVersion: "2024-11-05",
                    serverInfo: {name: "doc-office-mcp", version: "2.1.0"},
                    capabilities: {tools: {}, resources: {}},
                },
            };
        }

        if (req.method === "notifications/initialized") {
            return {jsonrpc: "2.0", id, result: {ok: true}};
        }

        if (req.method === "resources/list") {
            const snapWs = this.snapshotServerWorkspace("mcp-res-list");
            try {
                const sdk = createOffice(snapWs);
                const resources: Array<{uri: string; name: string; description: string; mimeType: string}> = [
                    {
                        uri: "office://workspace/context",
                        name: "Workspace Context Pack",
                        description: "All Docs, Sheets, Slides, Boards and cross-unit live bindings in one compact summary",
                        mimeType: "application/json",
                    },
                    {
                        uri: "office://wiki/graph",
                        name: "Office Wiki Knowledge Graph",
                        description: "Page hierarchy, [[wikilinks]], bidirectional backlinks, and broken links",
                        mimeType: "application/json",
                    },
                ];
                for (const u of sdk.listUnits()) {
                    resources.push({
                        uri: `office://unit/${u.id}`,
                        name: `${u.title || u.id} (.${u.kind})`,
                        description: `Live CRDT ${u.kind} unit (${u.id})`,
                        mimeType: u.kind === "doc" ? "text/markdown" : "application/json",
                    });
                    if (u.kind === "sheet") {
                        resources.push({
                            uri: `office://bases/${u.id}`,
                            name: `${u.title || u.id} (Bases Kanban & Timeline)`,
                            description: `Structured Bases tracker records for sheet ${u.id}`,
                            mimeType: "application/json",
                        });
                    }
                    if (u.kind === "spec") {
                        resources.push({
                            uri: `office://spec/${u.id}`,
                            name: `${u.title || u.id} (Spec JSON + Readiness Lint)`,
                            description: `Normalized Spec document and readiness lint report for ${u.id}`,
                            mimeType: "application/json",
                        });
                        resources.push({
                            uri: `office://spec/${u.id}/markdown`,
                            name: `${u.title || u.id} (Spec Markdown)`,
                            description: `Rendered Markdown export for Spec unit ${u.id}`,
                            mimeType: "text/markdown",
                        });
                    }
                }
                for (const proj of snapWs.listProjects()) {
                    resources.push({
                        uri: `office://project/${proj.id}/bundle`,
                        name: `Project Bundle: ${proj.key} · ${proj.name}`,
                        description: `Aggregated Project Context Bundle (Constitution, Non-Goals, Specs, Readiness, linked 6-App assets) for project ${proj.id}`,
                        mimeType: "text/markdown",
                    });
                }
                return {jsonrpc: "2.0", id, result: {resources}};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        if (req.method === "resources/read") {
            const uri = String(req.params?.uri ?? "");
            if (this.governance) {
                const policy = this.governance.getPolicy();
                if (policy && policy.allowAgentAccessRestricted === false) {
                    let targetResourceUnitId: string | null = null;
                    if (uri.startsWith("office://unit/")) {
                        targetResourceUnitId = decodeURIComponent(uri.slice("office://unit/".length));
                    } else if (uri.startsWith("office://bases/")) {
                        targetResourceUnitId = decodeURIComponent(uri.slice("office://bases/".length));
                    } else if (uri.startsWith("office://spec/")) {
                        const rawTail = uri.slice("office://spec/".length);
                        targetResourceUnitId = rawTail.endsWith("/markdown")
                            ? decodeURIComponent(rawTail.slice(0, -"/markdown".length))
                            : decodeURIComponent(rawTail);
                    }
                    if (
                        targetResourceUnitId &&
                        this.governance.getUnitClassification(targetResourceUnitId) === "restricted"
                    ) {
                        this.governance.recordAudit({
                            actor: requestActor,
                            actorKind: "agent",
                            action: "mcp.blocked_by_policy",
                            targetId: targetResourceUnitId,
                            detail: `Blocked access to restricted unit ${targetResourceUnitId} via resources/read (POLICY_RESTRICTED_UNIT)`,
                            outcome: "blocked",
                        });
                        return {
                            jsonrpc: "2.0",
                            id,
                            error: {
                                code: -32005,
                                message: `POLICY_RESTRICTED_UNIT: Access to restricted unit "${targetResourceUnitId}" is blocked by workspace policy`,
                            },
                        };
                    }
                }
            }
            const snapWs = this.snapshotServerWorkspace("mcp-res-read");
            try {
                const sdk = createOffice(snapWs);
                if (uri === "office://workspace/context") {
                    return {
                        jsonrpc: "2.0",
                        id,
                        result: {
                            contents: [{uri, mimeType: "application/json", text: JSON.stringify(sdk.contextPack(), null, 2)}],
                        },
                    };
                }
                if (uri === "office://wiki/graph") {
                    return {
                        jsonrpc: "2.0",
                        id,
                        result: {
                            contents: [{uri, mimeType: "application/json", text: JSON.stringify(sdk.wikiGraph(), null, 2)}],
                        },
                    };
                }
                if (uri.startsWith("office://bases/")) {
                    const unitId = decodeURIComponent(uri.slice("office://bases/".length));
                    return {
                        jsonrpc: "2.0",
                        id,
                        result: {
                            contents: [{uri, mimeType: "application/json", text: JSON.stringify(sdk.bases(unitId), null, 2)}],
                        },
                    };
                }
                if (uri.startsWith("office://project/") && uri.endsWith("/bundle")) {
                    const projectId = decodeURIComponent(uri.slice("office://project/".length, -"/bundle".length));
                    if (!snapWs.getProject(projectId)) {
                        return {jsonrpc: "2.0", id, error: {code: -32602, message: `Project not found: ${projectId}`}};
                    }
                    const bundle = buildProjectContextBundle(snapWs, projectId);
                    return {
                        jsonrpc: "2.0",
                        id,
                        result: {
                            contents: [{uri, mimeType: "text/markdown", text: bundle.markdown}],
                        },
                    };
                }
                if (uri.startsWith("office://spec/")) {
                    const rawTail = uri.slice("office://spec/".length);
                    if (rawTail.endsWith("/markdown")) {
                        const unitId = decodeURIComponent(rawTail.slice(0, -"/markdown".length));
                        const meta = snapWs.getUnitMeta(unitId);
                        if (!meta || meta.kind !== "spec") {
                            return {jsonrpc: "2.0", id, error: {code: -32602, message: `Spec unit not found: ${unitId}`}};
                        }
                        return {
                            jsonrpc: "2.0",
                            id,
                            result: {
                                contents: [{uri, mimeType: "text/markdown", text: sdk.spec(unitId).exportMarkdown()}],
                            },
                        };
                    }
                    const unitId = decodeURIComponent(rawTail);
                    const meta = snapWs.getUnitMeta(unitId);
                    if (!meta || meta.kind !== "spec") {
                        return {jsonrpc: "2.0", id, error: {code: -32602, message: `Spec unit not found: ${unitId}`}};
                    }
                    const specFacade = sdk.spec(unitId);
                    return {
                        jsonrpc: "2.0",
                        id,
                        result: {
                            contents: [
                                {
                                    uri,
                                    mimeType: "application/json",
                                    text: JSON.stringify(
                                        {
                                            unitId,
                                            spec: specFacade.getSpec(),
                                            lint: specFacade.lint(),
                                        },
                                        null,
                                        2,
                                    ),
                                },
                            ],
                        },
                    };
                }
                if (uri.startsWith("office://unit/")) {
                    const unitId = decodeURIComponent(uri.slice("office://unit/".length));
                    const meta = snapWs.getUnitMeta(unitId);
                    if (!meta) return {jsonrpc: "2.0", id, error: {code: -32602, message: `Unit not found: ${unitId}`}};
                    if (meta.kind === "doc") {
                        return {
                            jsonrpc: "2.0",
                            id,
                            result: {contents: [{uri, mimeType: "text/markdown", text: sdk.doc(unitId).exportMarkdown()}]},
                        };
                    }
                    if (meta.kind === "sheet") {
                        return {
                            jsonrpc: "2.0",
                            id,
                            result: {
                                contents: [
                                    {
                                        uri,
                                        mimeType: "application/json",
                                        text: JSON.stringify(sdk.sheet(unitId).readRangeEvaluated("A1:H25"), null, 2),
                                    },
                                ],
                            },
                        };
                    }
                    if (meta.kind === "database") {
                        return {
                            jsonrpc: "2.0",
                            id,
                            result: {
                                contents: [{uri, mimeType: "application/json", text: JSON.stringify(sdk.db(unitId).getSpec(), null, 2)}],
                            },
                        };
                    }
                    if (meta.kind === "notebook") {
                        return {
                            jsonrpc: "2.0",
                            id,
                            result: {
                                contents: [{uri, mimeType: "application/json", text: JSON.stringify(sdk.notebook(unitId).getSpec(), null, 2)}],
                            },
                        };
                    }
                    if (meta.kind === "form") {
                        return {
                            jsonrpc: "2.0",
                            id,
                            result: {
                                contents: [{uri, mimeType: "application/json", text: JSON.stringify(sdk.form(unitId).getSpec(), null, 2)}],
                            },
                        };
                    }
                    if (meta.kind === "spec") {
                        const specFacade = sdk.spec(unitId);
                        return {
                            jsonrpc: "2.0",
                            id,
                            result: {
                                contents: [
                                    {
                                        uri,
                                        mimeType: "application/json",
                                        text: JSON.stringify(
                                            {
                                                unitId,
                                                spec: specFacade.getSpec(),
                                                lint: specFacade.lint(),
                                            },
                                            null,
                                            2,
                                        ),
                                    },
                                ],
                            },
                        };
                    }
                    if (meta.kind === "workflow") {
                        const wf = sdk.workflow(unitId);
                        return {
                            jsonrpc: "2.0",
                            id,
                            result: {
                                contents: [{uri, mimeType: "application/json", text: JSON.stringify({unitId, spec: wf.getSpec(), topology: wf.topologicalOrder(), lint: wf.lint()}, null, 2)}],
                            },
                        };
                    }
                    if (meta.kind === "flags") {
                        const fl = sdk.flags(unitId);
                        return {
                            jsonrpc: "2.0",
                            id,
                            result: {
                                contents: [{uri, mimeType: "application/json", text: JSON.stringify({unitId, spec: fl.getSpec(), lint: fl.lint()}, null, 2)}],
                            },
                        };
                    }
                    if (meta.kind === "api") {
                        const api = sdk.api(unitId);
                        return {
                            jsonrpc: "2.0",
                            id,
                            result: {
                                contents: [{uri, mimeType: "application/json", text: JSON.stringify({unitId, spec: api.getSpec(), openapi: api.exportOpenApi(), lint: api.lint()}, null, 2)}],
                            },
                        };
                    }
                    if (meta.kind === "timeline") {
                        const tl = sdk.timeline(unitId);
                        return {
                            jsonrpc: "2.0",
                            id,
                            result: {
                                contents: [{uri, mimeType: "application/json", text: JSON.stringify({unitId, spec: tl.getSpec(), srt: tl.exportSrt(), lint: tl.lint()}, null, 2)}],
                            },
                        };
                    }
                    if (meta.kind === "diagram") {
                        const diag = sdk.diagram(unitId);
                        return {
                            jsonrpc: "2.0",
                            id,
                            result: {
                                contents: [{uri, mimeType: "application/json", text: JSON.stringify({unitId, spec: diag.getSpec(), mermaid: diag.exportMermaid(), lint: diag.lint()}, null, 2)}],
                            },
                        };
                    }
                    if (meta.kind === "dashboard") {
                        const dash = sdk.dashboard(unitId);
                        return {
                            jsonrpc: "2.0",
                            id,
                            result: {
                                contents: [{uri, mimeType: "application/json", text: JSON.stringify({unitId, header: dash.getSpec().header, widgets: dash.resolveWidgets(), lint: dash.lint()}, null, 2)}],
                            },
                        };
                    }
                    if (meta.kind === "design") {
                        const des = sdk.design(unitId);
                        return {
                            jsonrpc: "2.0",
                            id,
                            result: {
                                contents: [{uri, mimeType: "application/json", text: JSON.stringify({unitId, spec: des.getSpec(), cssTokens: des.exportCssTokens(), lint: des.lint()}, null, 2)}],
                            },
                        };
                    }
                    if (meta.kind === "issue") {
                        const iss = sdk.issue(unitId);
                        return {
                            jsonrpc: "2.0",
                            id,
                            result: {
                                contents: [{uri, mimeType: "application/json", text: JSON.stringify({unitId, spec: iss.getSpec(), markdown: iss.exportMarkdown(), lint: iss.lint()}, null, 2)}],
                            },
                        };
                    }
                    if (meta.kind === "schedule") {
                        const sch = sdk.schedule(unitId);
                        return {
                            jsonrpc: "2.0",
                            id,
                            result: {
                                contents: [{uri, mimeType: "application/json", text: JSON.stringify({unitId, spec: sch.getSpec(), ics: sch.exportIcs(), lint: sch.lint()}, null, 2)}],
                            },
                        };
                    }
                    return {
                        jsonrpc: "2.0",
                        id,
                        result: {
                            contents: [{uri, mimeType: "application/json", text: JSON.stringify(sdk.slide(unitId).listSlides(), null, 2)}],
                        },
                    };
                }
                return {jsonrpc: "2.0", id, error: {code: -32602, message: `Unknown resource URI: ${uri}`}};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        if (req.method === "tools/list") {
            const exposed = resolveExposedMcpTools(SEMANTIC_MCP_TOOLS, options?.toolset);
            return {
                jsonrpc: "2.0",
                id,
                result: {
                    tools: exposed.map(t => ({
                        name: t.name,
                        description: t.description,
                        inputSchema: t.inputSchema,
                    })),
                },
            };
        }

        if (req.method === "tools/call") {
            const name = String(req.params?.name ?? "");
            const rawArgs = req.params?.arguments;
            const args =
                typeof rawArgs === "object" && rawArgs !== null && !Array.isArray(rawArgs)
                    ? (rawArgs as Record<string, unknown>)
                    : {};
            try {
                const payload = this.executeTool(name, args, requestActor, options?.toolset);
                return {
                    jsonrpc: "2.0",
                    id,
                    result: {
                        content: [{type: "text", text: JSON.stringify(payload)}],
                        structuredContent: payload,
                    },
                };
            } catch (error) {
                if (error instanceof McpPolicyError) {
                    return {
                        jsonrpc: "2.0",
                        id,
                        error: {code: error.code, message: error.message},
                    };
                }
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

    private enforceToolPolicy(
        toolName: string,
        args: Record<string, unknown>,
        actor: string,
    ): {isMutating: boolean; targetUnitId?: string} {
        const targetUnitIds = extractTargetUnitIds(args);
        const primaryUnitId = targetUnitIds[0];
        const isMutating = !isReadOnlyMcpToolCall(toolName, args);

        if (!this.governance) {
            return {isMutating, targetUnitId: primaryUnitId};
        }

        const policy = this.governance.getPolicy();
        if (policy) {
            // Policy 2: Block agent access to restricted units
            if (policy.allowAgentAccessRestricted === false) {
                for (const uid of targetUnitIds) {
                    if (this.governance.getUnitClassification(uid) === "restricted") {
                        this.governance.recordAudit({
                            actor,
                            actorKind: "agent",
                            action: "mcp.blocked_by_policy",
                            targetId: uid,
                            detail: `Blocked access to restricted unit ${uid} via ${toolName} (POLICY_RESTRICTED_UNIT)`,
                            outcome: "blocked",
                        });
                        throw new McpPolicyError(
                            -32005,
                            `POLICY_RESTRICTED_UNIT: Access to restricted unit "${uid}" via ${toolName} is blocked by workspace policy`,
                        );
                    }
                }
            }

            // Policy 1: Require Worktree PR isolation for direct mutating tools
            if (policy.requireWorktreeForAgents === true && !isExemptFromWorktreeRequirement(toolName, args)) {
                this.governance.recordAudit({
                    actor,
                    actorKind: "agent",
                    action: "mcp.blocked_by_policy",
                    ...(primaryUnitId ? {targetId: primaryUnitId} : {}),
                    detail: `Blocked direct write tool ${toolName} (POLICY_WORKTREE_REQUIRED)`,
                    outcome: "blocked",
                });
                throw new McpPolicyError(
                    -32004,
                    `POLICY_WORKTREE_REQUIRED: Direct write tool "${toolName}" requires an isolated worktree (create one with worktree_create and pass worktreeId)`,
                );
            }
        }

        return {isMutating, targetUnitId: primaryUnitId};
    }

    private executeTool(
        name: string,
        args: Record<string, unknown>,
        defaultActor = "antigravity-mcp",
        toolset?: string,
    ): unknown {
        if (!isMcpToolAllowedByToolset(name, toolset)) {
            const actor =
                (typeof args.actor === "string" && args.actor.trim()) ||
                (typeof args.author === "string" && args.author.trim()) ||
                defaultActor;
            if (this.governance) {
                const targetUnitIds = extractTargetUnitIds(args);
                this.governance.recordAudit({
                    actor,
                    actorKind: "agent",
                    action: "mcp.blocked_by_policy",
                    ...(targetUnitIds[0] ? {targetId: targetUnitIds[0]} : {}),
                    detail: `Blocked out-of-scope tool ${name} under toolset "${toolset}" (POLICY_TOOLSET_FORBIDDEN)`,
                    outcome: "blocked",
                });
            }
            throw new McpPolicyError(
                -32003,
                `POLICY_TOOLSET_FORBIDDEN: Tool "${name}" is not permitted by active toolset scope "${toolset}"`,
            );
        }
        if (name === "office_invoke") {
            const targetTool = String(args.tool ?? "").trim();
            if (!targetTool || targetTool === "office_invoke") {
                throw new Error("tool name is required (and cannot recursively call office_invoke)");
            }
            const targetArgs =
                typeof args.arguments === "object" && args.arguments !== null && !Array.isArray(args.arguments)
                    ? (args.arguments as Record<string, unknown>)
                    : {};
            return this.executeTool(targetTool, targetArgs, defaultActor, toolset);
        }
        if (name === "office_batch") {
            const steps = Array.isArray(args.steps)
                ? (args.steps as Array<{tool: string; arguments?: Record<string, unknown>}>)
                : [];
            if (steps.length === 0 || steps.length > 20) {
                throw new Error("steps must contain between 1 and 20 actions");
            }
            // Pre-validate every batch step against toolset upfront so an unauthorized later step never partially mutates earlier steps
            for (let i = 0; i < steps.length; i++) {
                const step = steps[i];
                if (!step?.tool || step.tool === "office_batch") {
                    throw new Error(`Invalid batch step tool at index ${i}: ${String(step?.tool)}`);
                }
                if (!isMcpToolAllowedByToolset(step.tool, toolset)) {
                    throw new McpPolicyError(
                        -32003,
                        `POLICY_TOOLSET_FORBIDDEN: Tool "${step.tool}" at batch step ${i} is not permitted by active toolset scope "${toolset}"`,
                    );
                }
            }
            const results: Array<{index: number; tool: string; result: unknown}> = [];
            for (let i = 0; i < steps.length; i++) {
                const step = steps[i];
                const stepArgs =
                    typeof step.arguments === "object" && step.arguments !== null && !Array.isArray(step.arguments)
                        ? step.arguments
                        : {};
                results.push({
                    index: i,
                    tool: step.tool,
                    result: this.executeTool(step.tool, stepArgs, defaultActor, toolset),
                });
            }
            return {executed: results.length, results};
        }

        const actor =
            (typeof args.actor === "string" && args.actor.trim()) ||
            (typeof args.author === "string" && args.author.trim()) ||
            defaultActor;
        const {isMutating, targetUnitId} = this.enforceToolPolicy(name, args, actor);
        const result = this.dispatchTool(name, args, toolset);
        if (this.governance && isMutating) {
            this.governance.recordAudit({
                actor,
                actorKind: "agent",
                action: "mcp.tool_called",
                ...(targetUnitId ? {targetId: targetUnitId} : {}),
                detail: name,
                outcome: "allowed",
            });
        }
        return result;
    }

    private dispatchTool(name: string, args: Record<string, unknown>, toolset?: string): unknown {
        if (name === "office_discover_tools") {
            return discoverMcpTools(
                SEMANTIC_MCP_TOOLS,
                {
                    query: typeof args.query === "string" ? args.query : undefined,
                    category: typeof args.category === "string" ? args.category : undefined,
                    includeSchema: typeof args.includeSchema === "boolean" ? args.includeSchema : true,
                    limit: typeof args.limit === "number" ? args.limit : undefined,
                } satisfies DiscoverToolsQuery,
                toolset,
            );
        }
        if (name === "workspace_list") {
            return {
                docs: this.docs.listDocIds().filter(id => id !== "__workspace_meta__").map(id => {
                    const hub = this.docs.getOrCreate(id);
                    return {
                        id,
                        kind: this.inferDocKind(id, hub.doc.toJSON().type),
                    };
                }),
                sheets: this.sheets.listSheetIds().map(id => ({id, kind: "sheet"})),
                pendingWorktrees: this.worktrees.size,
            };
        }

        // ── Multi-Agent Coordination Tools (DurableCollabStore) ──────────
        if (name === "collab_claim_lease") {
            const targetUnitId = String(args.unitId ?? "");
            if (!targetUnitId) throw new Error("unitId is required");
            return this.collab.claimLease({
                unitId: targetUnitId,
                scope: String(args.scope ?? "all"),
                actor: String(args.actor ?? "ai-agent"),
                intent: String(args.intent ?? "Editing"),
                ttlMs: typeof args.ttlMs === "number" ? args.ttlMs : undefined,
                color: typeof args.color === "string" ? args.color : undefined,
            });
        }
        if (name === "collab_release_lease") {
            const targetUnitId = String(args.unitId ?? "");
            const released =
                typeof args.leaseId === "string" && args.leaseId
                    ? this.collab.releaseLease(args.leaseId)
                    : this.collab.releaseLease({
                          unitId: targetUnitId,
                          actor: String(args.actor ?? ""),
                          scope: typeof args.scope === "string" ? args.scope : undefined,
                      });
            return {released};
        }
        if (name === "collab_list_leases") {
            const targetUnitId = typeof args.unitId === "string" && args.unitId ? args.unitId : undefined;
            return {leases: this.collab.listLeases(targetUnitId)};
        }
        if (name === "collab_add_comment") {
            const targetUnitId = String(args.unitId ?? "");
            if (!targetUnitId) throw new Error("unitId is required");
            const comment = this.collab.addComment({
                unitId: targetUnitId,
                target: String(args.target ?? "document"),
                author: String(args.author ?? "ai-agent"),
                body: String(args.body ?? ""),
            });
            return {comment};
        }
        if (name === "collab_list_comments") {
            const targetUnitId = typeof args.unitId === "string" && args.unitId ? args.unitId : undefined;
            const comments = this.collab.listComments({
                unitId: targetUnitId,
                status: args.status === "open" || args.status === "resolved" ? args.status : undefined,
                mention: typeof args.mention === "string" ? args.mention : undefined,
            });
            return {comments};
        }
        if (name === "collab_resolve_comment") {
            const commentId = String(args.commentId ?? "");
            if (!commentId) throw new Error("commentId is required");
            const resolvedBy = String(args.resolvedBy ?? "ai-agent");
            if (typeof args.replyBody === "string" && args.replyBody.trim()) {
                this.collab.replyComment(commentId, {author: resolvedBy, body: args.replyBody.trim()});
            }
            const comment = this.collab.resolveComment(commentId, resolvedBy);
            return {comment};
        }
        if (name === "collab_audit_log") {
            const targetUnitId = typeof args.unitId === "string" && args.unitId ? args.unitId : undefined;
            if (typeof args.rollbackEditId === "string" && args.rollbackEditId) {
                return this.collab.coordinator.rollbackEdit(args.rollbackEditId);
            }
            return {
                audit: this.collab.coordinator.listAudit({
                    unitId: targetUnitId,
                    actor: typeof args.actor === "string" ? args.actor : undefined,
                }),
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
                return {
                    worktreeId: wt.id,
                    title: wt.title,
                    author: wt.author,
                    reviewUrl: this.buildWorktreeReviewUrl(wt.id),
                    units: wt.sdk.listUnits(),
                };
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
            return this.mergeWorktree(wtId, {force: Boolean(args.force)});
        }

        if (name === "office_sync_bindings") {
            const wtId = typeof args.worktreeId === "string" && args.worktreeId ? args.worktreeId : "";
            const targetUnitId = typeof args.unitId === "string" && args.unitId ? args.unitId : undefined;
            const dryRun = args.dryRun === true;
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                return dryRun ? wt.sdk.listBindings(targetUnitId) : wt.sdk.syncBindings(targetUnitId);
            }
            const snapWs = this.snapshotServerWorkspace("binding_sync");
            try {
                const sdk = createOffice(snapWs);
                const report = dryRun ? sdk.listBindings(targetUnitId) : sdk.syncBindings(targetUnitId);
                if (!dryRun && report.updatedCount > 0) {
                    const touched = new Set(report.bindings.filter(b => b.stale).map(b => b.targetUnitId));
                    for (const uid of touched) {
                        const u = snapWs.openUnit(uid);
                        if (u instanceof DocUnit) {
                            this.commitDocChildrenToHub(uid, u.readModel().children ?? [], "binding_sync");
                        }
                    }
                }
                return report;
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        if (name === "office_search") {
            const query = String(args.query ?? "");
            const limit = typeof args.limit === "number" ? args.limit : 30;
            const wtId = typeof args.worktreeId === "string" && args.worktreeId ? args.worktreeId : "";
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                return wt.sdk.search(query, limit);
            }
            const snapWs = this.snapshotServerWorkspace("search_runner");
            try {
                return createOffice(snapWs).search(query, limit);
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        if (name === "office_context_pack") {
            const wtId = typeof args.worktreeId === "string" && args.worktreeId ? args.worktreeId : "";
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                return wt.sdk.contextPack();
            }
            const snapWs = this.snapshotServerWorkspace("ctx_runner");
            try {
                return createOffice(snapWs).contextPack();
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        if (name === "office_pivot") {
            const unitId = String(args.unitId ?? "");
            const groupByCol = Number(args.groupByCol ?? 0);
            const valueCol = Number(args.valueCol ?? 1);
            if (!unitId) throw new Error("unitId is required");
            const wtId = typeof args.worktreeId === "string" && args.worktreeId ? args.worktreeId : "";
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                return wt.sdk.sheet(unitId).pivot(groupByCol, valueCol);
            }
            const snapWs = this.snapshotServerWorkspace("pivot_runner");
            try {
                return createOffice(snapWs).sheet(unitId).pivot(groupByCol, valueCol);
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        if (name === "slide_generate_from_doc") {
            const docUnitId = String(args.docUnitId ?? "");
            const slideUnitId = String(args.slideUnitId ?? "");
            if (!docUnitId || !slideUnitId) throw new Error("docUnitId and slideUnitId are required");
            const replace = Boolean(args.replace);
            const theme = typeof args.theme === "string"
                ? (args.theme as "clean-paper" | "executive-navy" | "warm-editorial" | "tech-violet")
                : "clean-paper";
            const wtId = typeof args.worktreeId === "string" && args.worktreeId ? args.worktreeId : "";
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const res = wt.sdk.generateDeckFromDoc({docUnitId, slideUnitId, replace, theme});
                return {worktreeId: wtId, ...res, diff: wt.diff()};
            }
            const snapWs = this.snapshotServerWorkspace("deck_gen");
            try {
                const sdk = createOffice(snapWs);
                const res = sdk.generateDeckFromDoc({docUnitId, slideUnitId, replace, theme});
                const seq = this.commitDocChildrenToHub(
                    slideUnitId,
                    sdk.slide(slideUnitId).unit.readModel().children ?? [],
                    "deck_gen",
                );
                return {...res, applied: true, seq};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        if (name === "worktree_discard") {
            const wtId = String(args.worktreeId ?? "");
            if (!wtId) throw new Error("worktreeId is required");
            return this.discardWorktree(wtId);
        }

        if (name === "wiki_graph") {
            const wtId = typeof args.worktreeId === "string" && args.worktreeId ? args.worktreeId : "";
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                return wt.sdk.wikiGraph();
            }
            const snapWs = this.snapshotServerWorkspace("wiki_graph");
            try {
                return createOffice(snapWs).wikiGraph();
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        if (name === "wiki_create_page") {
            const title = String(args.title ?? "").trim();
            if (!title) throw new Error("title is required");
            const slug = title
                .toLowerCase()
                .replace(/[^a-z0-9가-힣]+/g, "-")
                .replace(/^-|-$/g, "")
                .slice(0, 32);
            const newId =
                typeof args.unitId === "string" && args.unitId.trim()
                    ? args.unitId.trim()
                    : `doc-wiki-${slug || Date.now().toString(36)}`;
            const parentLine =
                typeof args.parentTitle === "string" && args.parentTitle.trim()
                    ? `상위: [[${args.parentTitle.trim()}]]`
                    : "";
            const bodyParts = [parentLine, typeof args.body === "string" ? args.body : ""].filter(Boolean);
            const snapWs = this.snapshotServerWorkspace("wiki_create");
            try {
                if (!snapWs.getUnitMeta(newId)) {
                    snapWs.createUnit({id: newId, kind: "doc", title});
                }
                const sdk = createOffice(snapWs);
                sdk.doc(newId).appendSection({
                    heading: title,
                    level: 1,
                    body: bodyParts.join("\n"),
                    bullets: Array.isArray(args.bullets) ? args.bullets.map(String) : undefined,
                });
                const seq = this.commitDocChildrenToHub(newId, sdk.doc(newId).unit.readModel().children ?? [], "antigravity-mcp");
                return {unitId: newId, title, applied: true, seq, wiki: sdk.wikiGraph()};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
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

        // ── Declarative Workspace Automation Tools (Stdio/HTTP Parity) ──
        if (name === "automation_list") {
            const limit =
                typeof args.logLimit === "number" && Number.isFinite(args.logLimit) && args.logLimit >= 0
                    ? Math.floor(args.logLimit)
                    : 20;
            return {
                rules: this.automationRules.map(r => structuredClone(r)),
                logs: this.automationLogs.slice(0, limit).map(l => structuredClone(l)),
            };
        }
        if (name === "automation_create") {
            const triggerObj =
                args.trigger && typeof args.trigger === "object" && !Array.isArray(args.trigger)
                    ? (args.trigger as AutomationRule["trigger"])
                    : ({kind: "manual"} as AutomationRule["trigger"]);
            const rule: AutomationRule = {
                id: `auto-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 6)}`,
                name: String(args.name ?? "Untitled Automation").trim() || "Untitled Automation",
                enabled: typeof args.enabled === "boolean" ? args.enabled : true,
                trigger: structuredClone(triggerObj),
                actions: Array.isArray(args.actions)
                    ? structuredClone(args.actions as AutomationAction[])
                    : [],
                createdAt: new Date().toISOString(),
                runCount: 0,
            };
            this.automationRules.push(rule);
            return {rule: structuredClone(rule)};
        }
        if (name === "automation_run") {
            const payload =
                args.payload && typeof args.payload === "object" && !Array.isArray(args.payload)
                    ? (args.payload as Record<string, unknown>)
                    : {};
            const resolveField = (rawPath: string): unknown => {
                const trimmed = rawPath.trim();
                if (!trimmed) return undefined;
                const cleanPath =
                    trimmed.startsWith("payload.") && !Object.prototype.hasOwnProperty.call(payload, "payload")
                        ? trimmed.slice("payload.".length)
                        : trimmed;
                if (Object.prototype.hasOwnProperty.call(payload, cleanPath)) return payload[cleanPath];
                const walk = (root: unknown, segs: string[]): unknown => {
                    let cur: unknown = root;
                    for (const seg of segs) {
                        if (cur === null || cur === undefined || typeof cur !== "object") return undefined;
                        cur = (cur as Record<string, unknown>)[seg];
                    }
                    return cur;
                };
                const segs = cleanPath.split(".").filter(Boolean);
                if (segs.length > 1) {
                    const nested = walk(payload, segs);
                    if (nested !== undefined) return nested;
                }
                if (payload.answers && typeof payload.answers === "object" && !Array.isArray(payload.answers)) {
                    const fromAnswers = walk(payload.answers, segs);
                    if (fromAnswers !== undefined) return fromAnswers;
                }
                if (payload.values && typeof payload.values === "object" && !Array.isArray(payload.values)) {
                    const fromValues = walk(payload.values, segs);
                    if (fromValues !== undefined) return fromValues;
                }
                return undefined;
            };
            const evalCondition = (cond: AutomationCondition): boolean => {
                const rawVal = resolveField(cond.field);
                if (cond.op === "equals") {
                    if (Array.isArray(rawVal)) return rawVal.some(item => String(item) === String(cond.value));
                    if (typeof cond.value === "boolean") {
                        if (typeof rawVal === "string") {
                            const low = rawVal.trim().toLowerCase();
                            if (low === "true" || low === "1") return cond.value === true;
                            if (low === "false" || low === "0") return cond.value === false;
                        }
                        return Boolean(rawVal) === cond.value;
                    }
                    if (typeof cond.value === "number") {
                        if (rawVal === null || rawVal === undefined || rawVal === "") return false;
                        return Number(rawVal) === cond.value;
                    }
                    return String(rawVal ?? "") === String(cond.value);
                }
                if (cond.op === "contains") {
                    const needle = String(cond.value).toLowerCase();
                    if (Array.isArray(rawVal)) return rawVal.some(item => String(item).toLowerCase().includes(needle));
                    return String(rawVal ?? "").toLowerCase().includes(needle);
                }
                if (cond.op === "gt" || cond.op === "lt") {
                    if (rawVal === null || rawVal === undefined || rawVal === "") return false;
                    const nl = typeof rawVal === "number" ? rawVal : Number(rawVal);
                    const nr = typeof cond.value === "number" ? cond.value : Number(cond.value);
                    if (typeof rawVal !== "boolean" && typeof cond.value !== "boolean" && Number.isFinite(nl) && Number.isFinite(nr)) {
                        return cond.op === "gt" ? nl > nr : nl < nr;
                    }
                    return cond.op === "gt" ? String(rawVal) > String(cond.value) : String(rawVal) < String(cond.value);
                }
                return false;
            };
            const interpolate = (tpl: string): string =>
                tpl.replace(/\{\{\s*payload\.([a-zA-Z0-9_.-]+)\s*\}\}/g, (_m, field: string) => {
                    const val = resolveField(field);
                    if (val === null || val === undefined) return "";
                    if (Array.isArray(val)) return val.map(v => String(v ?? "")).join(", ");
                    return String(val);
                });
            const interpolateVal = (value: unknown): unknown => {
                if (typeof value === "string") {
                    const exact = /^\{\{\s*payload\.([a-zA-Z0-9_.-]+)\s*\}\}$/.exec(value);
                    if (exact) {
                        const resolved = resolveField(exact[1]);
                        return resolved !== undefined ? resolved : "";
                    }
                    return interpolate(value);
                }
                if (Array.isArray(value)) return value.map(v => interpolateVal(v));
                if (value && typeof value === "object") {
                    const out: Record<string, unknown> = {};
                    for (const [k, v] of Object.entries(value as Record<string, unknown>)) {
                        out[k] = interpolateVal(v);
                    }
                    return out;
                }
                return value;
            };
            const runSingleRule = (rule: AutomationRule, triggerKind: AutomationTriggerKind): AutomationRunLog => {
                const timestamp = new Date().toISOString();
                const actionResults: Array<{type: string; ok: boolean; detail: string}> = [];
                for (const action of rule.actions) {
                    try {
                        if (action.type === "collab.add_comment") {
                            const targetUnit = interpolate(action.unitId);
                            const comment = this.collab.addComment({
                                unitId: targetUnit,
                                target: `automation:${rule.id}`,
                                author: action.author ? interpolate(action.author) : "automation",
                                body: interpolate(action.body),
                            });
                            actionResults.push({type: action.type, ok: true, detail: `Added comment ${comment.id}`});
                        } else if (action.type === "db.upsert_record") {
                            const dbUnitId = interpolate(action.dbUnitId);
                            const interpolatedValues = interpolateVal(action.values ?? {}) as Record<string, unknown>;
                            const snapWs = this.snapshotServerWorkspace("mcp-auto-db", {docIds: [dbUnitId], sheetIds: []});
                            try {
                                const db = createOffice(snapWs).db(dbUnitId);
                                const rec = db.upsertRecord({
                                    values: interpolatedValues,
                                    updatedBy: `automation:${rule.id}`,
                                });
                                this.commitDocChildrenToHub(dbUnitId, db.unit.readModel().children ?? [], "automation", db.unit.schemaVersion);
                                actionResults.push({type: action.type, ok: true, detail: `Upserted record ${rec.id} in ${dbUnitId}`});
                            } finally {
                                snapWs.dispose({discardHistory: true});
                            }
                        } else if (action.type === "notebook.run_all") {
                            const nbUnitId = interpolate(action.notebookUnitId);
                            const snapWs = this.snapshotServerWorkspace("mcp-auto-nb");
                            try {
                                const nb = createOffice(snapWs).notebook(nbUnitId);
                                const results = nb.runAll();
                                const errors = results.filter(r => r.outputKind === "error");
                                this.commitDocChildrenToHub(nbUnitId, nb.unit.readModel().children ?? [], "automation", nb.unit.schemaVersion);
                                actionResults.push({
                                    type: action.type,
                                    ok: errors.length === 0,
                                    detail:
                                        errors.length === 0
                                            ? `Executed ${results.length} cells in ${nbUnitId}`
                                            : `Executed ${results.length} cells in ${nbUnitId} (${errors.length} error(s): ${errors[0].error ?? "failed"})`,
                                });
                            } finally {
                                snapWs.dispose({discardHistory: true});
                            }
                        } else if (action.type === "bindings.sync") {
                            const targetUnit = action.unitId ? interpolate(action.unitId) : undefined;
                            const snapWs = this.snapshotServerWorkspace("mcp-auto-sync");
                            try {
                                const sdk = createOffice(snapWs);
                                const report = sdk.syncBindings(targetUnit);
                                const touchedUnitIds = new Set(
                                    report.bindings.filter(b => b.stale).map(b => b.targetUnitId),
                                );
                                for (const uid of touchedUnitIds) {
                                    const u = snapWs.openUnit(uid);
                                    if (u instanceof DocUnit) {
                                        this.commitDocChildrenToHub(uid, u.readModel().children ?? [], "automation", u.schemaVersion);
                                    }
                                }
                                actionResults.push({
                                    type: action.type,
                                    ok: report.errorCount === 0,
                                    detail: `Synced ${report.updatedCount}/${report.totalBindings} bindings`,
                                });
                            } finally {
                                snapWs.dispose({discardHistory: true});
                            }
                        } else if (action.type === "webhook.post") {
                            const targetUrl = interpolate(action.url);
                            actionResults.push({
                                type: action.type,
                                ok: true,
                                detail: action.dryRun !== false ? `[dry-run] POST ${targetUrl}` : `Queued webhook to ${targetUrl}`,
                            });
                        } else {
                            const unkType = (action as unknown as {type: string}).type;
                            actionResults.push({type: unkType, ok: true, detail: `Executed ${unkType}`});
                        }
                    } catch (err) {
                        actionResults.push({
                            type: (action as {type: string}).type,
                            ok: false,
                            detail: err instanceof Error ? err.message : String(err),
                        });
                    }
                }
                rule.lastRunAt = timestamp;
                rule.runCount += 1;
                const log: AutomationRunLog = {
                    id: `run-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 6)}`,
                    ruleId: rule.id,
                    ruleName: rule.name,
                    triggerKind,
                    payload: structuredClone(payload),
                    timestamp,
                    ok: actionResults.every(r => r.ok),
                    actionResults,
                };
                this.automationLogs.unshift(log);
                if (this.automationLogs.length > 500) this.automationLogs.length = 500;
                return structuredClone(log);
            };

            if (typeof args.ruleId === "string" && args.ruleId.trim()) {
                const rule = this.automationRules.find(r => r.id === args.ruleId);
                if (!rule) throw new Error(`Automation rule not found: ${args.ruleId}`);
                return {log: runSingleRule(rule, "manual")};
            }
            const triggerKind = (typeof args.triggerKind === "string" ? args.triggerKind : "manual") as AutomationTriggerKind;
            const payloadUnitId = typeof payload.unitId === "string" ? payload.unitId : "";
            const matched = this.automationRules.filter(
                r =>
                    r.enabled &&
                    r.trigger.kind === triggerKind &&
                    (!r.trigger.unitId || r.trigger.unitId === payloadUnitId) &&
                    (!r.trigger.conditions || r.trigger.conditions.every(evalCondition)),
            );
            return {logs: matched.map(rule => runSingleRule(rule, triggerKind))};
        }

        if (name === "project_list") {
            const validStatuses = new Set<ProjectStatus>(["discovery", "planning", "in_progress", "launched", "archived"]);
            const status =
                typeof args.status === "string" && validStatuses.has(args.status as ProjectStatus)
                    ? (args.status as ProjectStatus)
                    : undefined;
            const wtIdOpt = typeof args.worktreeId === "string" && args.worktreeId ? args.worktreeId : "";
            if (wtIdOpt) {
                const wt = this.worktrees.get(wtIdOpt);
                if (!wt) throw new Error(`Worktree not found: ${wtIdOpt}`);
                const projects = wt.sdk.listProjects(status);
                return {worktreeId: wtIdOpt, count: projects.length, projects};
            }
            const projects = this.readServerProjects(status);
            return {count: projects.length, projects};
        }

        if (name === "project_create") {
            const projName = String(args.name ?? "").trim();
            if (!projName) throw new Error("name is required");
            const validStatuses = new Set<ProjectStatus>(["discovery", "planning", "in_progress", "launched", "archived"]);
            const projectInput = {
                id: typeof args.id === "string" && args.id.trim() ? args.id.trim() : undefined,
                name: projName,
                key: typeof args.key === "string" && args.key.trim() ? args.key.trim() : undefined,
                description: typeof args.description === "string" ? args.description : undefined,
                owner: typeof args.owner === "string" ? args.owner : undefined,
                targetRelease: typeof args.targetRelease === "string" ? args.targetRelease : undefined,
                status:
                    typeof args.status === "string" && validStatuses.has(args.status as ProjectStatus)
                        ? (args.status as ProjectStatus)
                        : undefined,
                color: typeof args.color === "string" ? args.color : undefined,
                constitution: Array.isArray(args.constitution)
                    ? args.constitution.map(String).filter(s => s.trim().length > 0)
                    : undefined,
                nonGoals: Array.isArray(args.nonGoals)
                    ? args.nonGoals.map(String).filter(s => s.trim().length > 0)
                    : undefined,
            };
            const wtIdOpt = typeof args.worktreeId === "string" && args.worktreeId ? args.worktreeId : "";
            if (wtIdOpt) {
                const wt = this.worktrees.get(wtIdOpt);
                if (!wt) throw new Error(`Worktree not found: ${wtIdOpt}`);
                const project = wt.sdk.createProject(projectInput);
                return {worktreeId: wtIdOpt, project};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-project-create");
            try {
                const project = snapWs.createProject(projectInput);
                this.upsertServerProject(project);
                return {applied: true, project};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        if (name === "spec_create_from_template") {
            const title = String(args.title ?? "").trim();
            if (!title) throw new Error("title is required");
            const slug = title
                .toLowerCase()
                .replace(/[^a-z0-9가-힣]+/g, "-")
                .replace(/^-|-$/g, "")
                .slice(0, 32);
            const targetUnitId =
                typeof args.unitId === "string" && args.unitId.trim()
                    ? args.unitId.trim()
                    : `spec-${slug || Date.now().toString(36)}`;
            const templateKind = (typeof args.templateKind === "string" ? args.templateKind : "prd") as SpecTemplateKind;
            const tplOpts = {
                projectId: typeof args.projectId === "string" ? args.projectId : undefined,
                title,
                owner: typeof args.owner === "string" ? args.owner : undefined,
                targetRelease: typeof args.targetRelease === "string" ? args.targetRelease : undefined,
            };
            const wtIdOpt = typeof args.worktreeId === "string" && args.worktreeId ? args.worktreeId : "";
            if (wtIdOpt) {
                const wt = this.worktrees.get(wtIdOpt);
                if (!wt) throw new Error(`Worktree not found: ${wtIdOpt}`);
                const specFacade = wt.sdk.spec(targetUnitId);
                const spec = specFacade.applyTemplate(templateKind, tplOpts);
                return {worktreeId: wtIdOpt, unitId: targetUnitId, spec, lint: specFacade.lint(), diff: wt.diff()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-spec-create");
            try {
                const specFacade = createOffice(snapWs).spec(targetUnitId);
                const spec = specFacade.applyTemplate(templateKind, tplOpts);
                const seq = this.commitDocChildrenToHub(
                    targetUnitId,
                    specFacade.unit.readModel().children ?? [],
                    "antigravity-mcp",
                    specFacade.unit.schemaVersion,
                );
                this.syncWorkspaceProjectToMeta(snapWs, spec.header.projectId);
                return {unitId: targetUnitId, applied: true, seq, spec, lint: specFacade.lint()};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        if (name === "spec_agent_bundle") {
            const targetUnitId = typeof args.unitId === "string" ? args.unitId.trim() : "";
            const targetProjectId = typeof args.projectId === "string" ? args.projectId.trim() : "";
            if (!targetUnitId && !targetProjectId) {
                throw new Error("Either unitId or projectId is required");
            }
            const includeMcpInstructions =
                typeof args.includeMcpInstructions === "boolean" ? args.includeMcpInstructions : undefined;
            const wtIdOpt = typeof args.worktreeId === "string" && args.worktreeId ? args.worktreeId : "";
            if (wtIdOpt) {
                const wt = this.worktrees.get(wtIdOpt);
                if (!wt) throw new Error(`Worktree not found: ${wtIdOpt}`);
                if (targetUnitId) {
                    const bundle = wt.sdk.spec(targetUnitId).buildAgentPromptBundle({includeMcpInstructions});
                    return {
                        kind: "spec",
                        worktreeId: wtIdOpt,
                        unitId: targetUnitId,
                        markdown: bundle.markdown,
                        json: bundle.json,
                    };
                }
                const bundle = buildProjectContextBundle(wt.shadowWorkspace, targetProjectId);
                return {kind: "project", worktreeId: wtIdOpt, ...bundle};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-spec-bundle");
            try {
                if (targetUnitId) {
                    const bundle = createOffice(snapWs).spec(targetUnitId).buildAgentPromptBundle({includeMcpInstructions});
                    return {
                        kind: "spec",
                        unitId: targetUnitId,
                        markdown: bundle.markdown,
                        json: bundle.json,
                    };
                }
                const bundle = buildProjectContextBundle(snapWs, targetProjectId);
                return {kind: "project", ...bundle};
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
            const snapWs = this.snapshotServerWorkspace("mcp-doc-edit", {docIds: [unitId], sheetIds: []});
            try {
                const sdk = createOffice(snapWs);
                sdk.doc(unitId).appendSection(input);
                const seq = this.commitDocChildrenToHub(unitId, sdk.doc(unitId).unit.readModel().children ?? [], "antigravity-mcp");
                return {unitId, applied: true, seq, lint: sdk.doc(unitId).lint()};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        if (name === "doc_read") {
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const doc = wt.sdk.doc(unitId);
                return {unitId, worktreeId: wtId, text: doc.readText(), outline: doc.readOutline(), blocks: doc.readBlocks()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-doc-read", {docIds: [unitId], sheetIds: []});
            try {
                const doc = createOffice(snapWs).doc(unitId);
                return {unitId, text: doc.readText(), outline: doc.readOutline(), blocks: doc.readBlocks()};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        if (name === "doc_replace_text") {
            const find = String(args.find ?? "");
            const replacement = String(args.replacement ?? args.replace ?? "");
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const replacedCount = wt.sdk.doc(unitId).replaceText(find, replacement);
                return {unitId, worktreeId: wtId, replacedCount, diff: wt.diff()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-doc-replace", {docIds: [unitId], sheetIds: []});
            try {
                const sdk = createOffice(snapWs);
                const replacedCount = sdk.doc(unitId).replaceText(find, replacement);
                const seq =
                    replacedCount > 0
                        ? this.commitDocChildrenToHub(unitId, sdk.doc(unitId).unit.readModel().children ?? [], "antigravity-mcp")
                        : undefined;
                return {unitId, replacedCount, seq};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        if (name === "sheet_read_range") {
            const range = String(args.range ?? "A1:D10");
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                return {unitId, worktreeId: wtId, range, cells: wt.sdk.sheet(unitId).readRangeEvaluated(range)};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-sheet-read", {docIds: [], sheetIds: [unitId]});
            try {
                return {unitId, range, cells: createOffice(snapWs).sheet(unitId).readRangeEvaluated(range)};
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
            this.sheets.getOrCreate(unitId);
            const snapWs = this.snapshotServerWorkspace("mcp-sheet-edit", {docIds: [], sheetIds: [unitId]});
            try {
                const sdk = createOffice(snapWs);
                const facade = sdk.sheet(unitId);
                for (const [ref, val] of Object.entries(cells)) facade.setCell(ref, val);
                const room = this.sheets.getOrCreate(unitId);
                const entries = facade.unit.readRange({
                    row: 0,
                    column: 0,
                    rowCount: facade.unit.rows,
                    columnCount: facade.unit.columns,
                    limit: 50_000,
                });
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
            const snapWs = this.snapshotServerWorkspace("mcp-slide-edit", {docIds: [unitId], sheetIds: []});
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

        if (name === "slide_add_table") {
            const slideIndex = Number(args.slideIndex ?? 0);
            const rows = Array.isArray(args.rows)
                ? (args.rows as unknown[]).map(r => (Array.isArray(r) ? r.map(c => String(c ?? "")) : []))
                : [];
            const opts = {
                rows,
                headerFill: typeof args.headerFill === "string" ? args.headerFill : undefined,
                x: typeof args.x === "number" ? args.x : undefined,
                y: typeof args.y === "number" ? args.y : undefined,
                width: typeof args.width === "number" ? args.width : undefined,
                height: typeof args.height === "number" ? args.height : undefined,
            };
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const path = wt.sdk.slide(unitId).addTable(slideIndex, opts);
                return {worktreeId: wtId, unitId, path, diff: wt.diff()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-slide-table", {docIds: [unitId], sheetIds: []});
            try {
                const sdk = createOffice(snapWs);
                const path = sdk.slide(unitId).addTable(slideIndex, opts);
                const seq = this.commitDocChildrenToHub(unitId, sdk.slide(unitId).unit.readModel().children ?? [], "antigravity-mcp");
                return {unitId, applied: true, seq, path};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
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
            const opts = {
                kind,
                title: typeof args.title === "string" ? args.title : undefined,
                data,
                accentColor: typeof args.accentColor === "string" ? args.accentColor : undefined,
                x: typeof args.x === "number" ? args.x : undefined,
                y: typeof args.y === "number" ? args.y : undefined,
                width: typeof args.width === "number" ? args.width : undefined,
                height: typeof args.height === "number" ? args.height : undefined,
            };
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const path = wt.sdk.slide(unitId).addChart(slideIndex, opts);
                return {worktreeId: wtId, unitId, path, diff: wt.diff()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-slide-chart");
            try {
                const sdk = createOffice(snapWs);
                const path = sdk.slide(unitId).addChart(slideIndex, opts);
                const seq = this.commitDocChildrenToHub(unitId, sdk.slide(unitId).unit.readModel().children ?? [], "antigravity-mcp");
                return {unitId, applied: true, seq, path};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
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
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                wt.sdk.sheet(unitId).range(range).setValidation(rule);
                return {worktreeId: wtId, unitId, range, rule, diff: wt.diff()};
            }
            this.sheets.getOrCreate(unitId);
            const snapWs = this.snapshotServerWorkspace("mcp-sheet-validation", {docIds: [], sheetIds: [unitId]});
            try {
                const sdk = createOffice(snapWs);
                const sheetRange = sdk.sheet(unitId).range(range);
                sheetRange.setValidation(rule);
                const room = this.sheets.getOrCreate(unitId);
                const ops = [];
                for (let r = sheetRange.r0; r <= sheetRange.r1; r++) {
                    for (let c = sheetRange.c0; c <= sheetRange.c1; c++) {
                        const cell = sdk.sheet(unitId).unit.getCell(r, c);
                        ops.push(...room.sheet.setCell(r, c, {validation: cell.validation ?? ""} as SparseCellPatch));
                    }
                }
                if (ops.length > 0) this.sheets.submitOps(unitId, ops);
                return {unitId, applied: true, range, rule};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        if (name === "form_get") {
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const form = wt.sdk.form(unitId);
                return {
                    unitId,
                    worktreeId: wtId,
                    spec: form.getSpec(),
                    summary: form.getSummary(),
                    responses: form.listResponses(),
                };
            }
            const snapWs = this.snapshotServerWorkspace("mcp-form-get", {
                docIds: [unitId],
                sheetIds: this.sheets.listSheetIds(),
            });
            try {
                const form = createOffice(snapWs).form(unitId);
                return {
                    unitId,
                    spec: form.getSpec(),
                    summary: form.getSummary(),
                    responses: form.listResponses(),
                };
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        if (name === "form_configure") {
            const patch = {
                ...(typeof args.title === "string" ? {title: args.title} : {}),
                ...(typeof args.description === "string" ? {description: args.description} : {}),
                ...(typeof args.targetSheetId === "string" ? {targetSheetId: args.targetSheetId} : {}),
                ...(typeof args.submitLabel === "string" ? {submitLabel: args.submitLabel} : {}),
                ...(Array.isArray(args.fields) ? {fields: args.fields as never} : {}),
            };
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const form = wt.sdk.form(unitId);
                const spec = form.setSpec(patch);
                form.ensureTargetSheet();
                return {worktreeId: wtId, unitId, spec, diff: wt.diff()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-form-config", {
                docIds: [unitId],
                sheetIds: this.sheets.listSheetIds(),
            });
            try {
                const sdk = createOffice(snapWs);
                const form = sdk.form(unitId);
                const spec = form.setSpec(patch);
                const targetSheet = form.ensureTargetSheet();
                const seq = this.commitDocChildrenToHub(
                    unitId,
                    form.unit.readModel().children ?? [],
                    "antigravity-mcp",
                    form.unit.schemaVersion,
                );
                this.syncSheetUnitToStore(spec.targetSheetId, targetSheet);
                return {unitId, applied: true, seq, spec};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        if (name === "form_submit_response") {
            const answers = (args.answers && typeof args.answers === "object" ? args.answers : {}) as Record<
                string,
                string | number | boolean | null | undefined
            >;
            const timestamp = typeof args.timestamp === "string" ? args.timestamp : undefined;
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const result = wt.sdk.form(unitId).submitResponse(answers, {timestamp});
                return {worktreeId: wtId, unitId, ...result, diff: wt.diff()};
            }
            const result = this.submitFormResponse(unitId, answers, {timestamp});
            return {applied: true, ...result};
        }

        // ── Relational Database (Bases v2) Tools ─────────────────────────
        if (name === "db_get") {
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                return {worktreeId: wtId, unitId, spec: wt.sdk.db(unitId).getSpec()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-db-get", {docIds: [unitId], sheetIds: []});
            try {
                const db = createOffice(snapWs).db(unitId);
                return {unitId, spec: db.getSpec()};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        if (name === "db_add_column") {
            const colInput = {
                id: typeof args.id === "string" ? args.id : undefined,
                name: String(args.name ?? "새 컬럼"),
                type: (typeof args.type === "string" ? args.type : "text") as never,
                options: Array.isArray(args.options) ? args.options.map(String) : undefined,
                width: typeof args.width === "number" ? args.width : undefined,
                required: typeof args.required === "boolean" ? args.required : undefined,
            };
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const column = wt.sdk.db(unitId).addColumn(colInput);
                return {worktreeId: wtId, unitId, column, diff: wt.diff()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-db-add-col", {docIds: [unitId], sheetIds: []});
            try {
                const db = createOffice(snapWs).db(unitId);
                const column = db.addColumn(colInput);
                const seq = this.commitDocChildrenToHub(
                    unitId,
                    db.unit.readModel().children ?? [],
                    "antigravity-mcp",
                    db.unit.schemaVersion,
                );
                return {unitId, applied: true, seq, column};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        if (name === "db_upsert_record") {
            const values = (args.values && typeof args.values === "object" ? args.values : {}) as Record<string, unknown>;
            const recInput = {
                id: typeof args.id === "string" ? args.id : undefined,
                values,
                updatedBy: typeof args.updatedBy === "string" ? args.updatedBy : undefined,
            };
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const record = wt.sdk.db(unitId).upsertRecord(recInput);
                return {worktreeId: wtId, unitId, record, diff: wt.diff()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-db-upsert", {docIds: [unitId], sheetIds: []});
            try {
                const db = createOffice(snapWs).db(unitId);
                const record = db.upsertRecord(recInput);
                const seq = this.commitDocChildrenToHub(
                    unitId,
                    db.unit.readModel().children ?? [],
                    "antigravity-mcp",
                    db.unit.schemaVersion,
                );
                return {unitId, applied: true, seq, record};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        if (name === "db_query") {
            const queryOpts = {
                search: typeof args.search === "string" ? args.search : undefined,
                where: Array.isArray(args.where) ? (args.where as never) : undefined,
                sortBy: args.sortBy && typeof args.sortBy === "object" ? (args.sortBy as never) : undefined,
                limit: typeof args.limit === "number" ? args.limit : undefined,
            };
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const records = wt.sdk.db(unitId).queryRecords(queryOpts);
                return {worktreeId: wtId, unitId, count: records.length, records};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-db-query", {docIds: [unitId], sheetIds: []});
            try {
                const records = createOffice(snapWs).db(unitId).queryRecords(queryOpts);
                return {unitId, count: records.length, records};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        // ── Executable Notebook Tools ────────────────────────────────────
        if (name === "notebook_get") {
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const nb = wt.sdk.notebook(unitId);
                return {worktreeId: wtId, unitId, spec: nb.getSpec(), dataSources: nb.listDataSources()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-nb-get", {docIds: [unitId], sheetIds: []});
            try {
                const nb = createOffice(snapWs).notebook(unitId);
                return {unitId, spec: nb.getSpec(), dataSources: nb.listDataSources()};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        if (name === "notebook_add_cell") {
            const cellInput = {
                id: typeof args.id === "string" ? args.id : undefined,
                name: typeof args.name === "string" ? args.name : undefined,
                type: (args.type === "markdown" || args.type === "js" ? args.type : "sql") as "markdown" | "sql" | "js",
                source: String(args.source ?? ""),
            };
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const cell = wt.sdk.notebook(unitId).addCell(cellInput);
                return {worktreeId: wtId, unitId, cell, diff: wt.diff()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-nb-add-cell", {docIds: [unitId], sheetIds: []});
            try {
                const nb = createOffice(snapWs).notebook(unitId);
                const cell = nb.addCell(cellInput);
                const seq = this.commitDocChildrenToHub(
                    unitId,
                    nb.unit.readModel().children ?? [],
                    "antigravity-mcp",
                    nb.unit.schemaVersion,
                );
                return {unitId, applied: true, seq, cell};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        if (name === "notebook_run") {
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const nb = wt.sdk.notebook(unitId);
                const results = typeof args.cellId === "string" && args.cellId ? [nb.runCell(args.cellId)] : nb.runAll();
                return {worktreeId: wtId, unitId, results, diff: wt.diff()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-nb-run");
            try {
                const nb = createOffice(snapWs).notebook(unitId);
                const results = typeof args.cellId === "string" && args.cellId ? [nb.runCell(args.cellId)] : nb.runAll();
                const seq = this.commitDocChildrenToHub(
                    unitId,
                    nb.unit.readModel().children ?? [],
                    "antigravity-mcp",
                    nb.unit.schemaVersion,
                );
                return {unitId, applied: true, seq, results};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        // ── Spec Studio Tools ────────────────────────────────────────────
        if (name === "spec_get") {
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const specFacade = wt.sdk.spec(unitId);
                const spec = specFacade.getSpec();
                const lint = specFacade.lint();
                const graph = wt.sdk.traceabilityGraph();
                const traceability = {
                    outgoing: graph.edges.filter(e => e.fromUnitId === unitId),
                    backlinks: graph.backlinksByUnitId[unitId] ?? [],
                };
                return {worktreeId: wtId, unitId, spec, lint, traceability};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-spec-get", {docIds: [unitId], sheetIds: [], includeProjects: true});
            try {
                const sdk = createOffice(snapWs);
                const specFacade = sdk.spec(unitId);
                const spec = specFacade.getSpec();
                const lint = specFacade.lint();
                const graph = sdk.traceabilityGraph();
                const traceability = {
                    outgoing: graph.edges.filter(e => e.fromUnitId === unitId),
                    backlinks: graph.backlinksByUnitId[unitId] ?? [],
                };
                return {unitId, spec, lint, traceability};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        if (name === "spec_upsert_requirement") {
            const acceptanceCriteria: SpecAcceptanceCriterion[] | undefined = Array.isArray(args.acceptanceCriteria)
                ? args.acceptanceCriteria.map((item, idx) => {
                      if (typeof item === "string") {
                          return {id: `ac-${idx + 1}`, text: item, done: false};
                      }
                      const obj = item && typeof item === "object" ? (item as Record<string, unknown>) : {};
                      return {
                          id: typeof obj.id === "string" && obj.id.trim() ? obj.id.trim() : `ac-${idx + 1}`,
                          text: typeof obj.text === "string" ? obj.text : String(item ?? ""),
                          done: Boolean(obj.done),
                          ...(typeof obj.verifiedBy === "string" && obj.verifiedBy ? {verifiedBy: obj.verifiedBy} : {}),
                          ...(typeof obj.verifiedAt === "string" && obj.verifiedAt ? {verifiedAt: obj.verifiedAt} : {}),
                      };
                  })
                : undefined;
            const reqInput = {
                reqId: typeof args.reqId === "string" && args.reqId.trim() ? args.reqId.trim() : undefined,
                sectionId: typeof args.sectionId === "string" ? args.sectionId : undefined,
                title: typeof args.title === "string" ? args.title : undefined,
                userStory: typeof args.userStory === "string" ? args.userStory : undefined,
                priority: typeof args.priority === "string" ? (args.priority as SpecReqPriority) : undefined,
                status: typeof args.status === "string" ? (args.status as SpecReqStatus) : undefined,
                acceptanceCriteria,
                linkedKpiRef: typeof args.linkedKpiRef === "string" ? args.linkedKpiRef : undefined,
                evidenceUrl: typeof args.evidenceUrl === "string" ? args.evidenceUrl : undefined,
                owner: typeof args.owner === "string" ? args.owner : undefined,
            };
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const specFacade = wt.sdk.spec(unitId);
                const requirement = specFacade.upsertRequirement(reqInput);
                return {worktreeId: wtId, unitId, requirement, lint: specFacade.lint(), diff: wt.diff()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-spec-upsert-req", {docIds: [unitId], sheetIds: []});
            try {
                const specFacade = createOffice(snapWs).spec(unitId);
                const requirement = specFacade.upsertRequirement(reqInput);
                const seq = this.commitDocChildrenToHub(
                    unitId,
                    specFacade.unit.readModel().children ?? [],
                    "antigravity-mcp",
                    specFacade.unit.schemaVersion,
                );
                return {unitId, applied: true, seq, requirement, lint: specFacade.lint()};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        if (name === "spec_link_artifact") {
            const targetUnitId = String(args.targetUnitId ?? "").trim();
            if (!targetUnitId) throw new Error("targetUnitId is required");
            const embedInput = {
                sectionId: typeof args.sectionId === "string" ? args.sectionId : undefined,
                targetKind: (typeof args.targetKind === "string" ? args.targetKind : "sheet") as SpecEmbedTargetKind,
                targetUnitId,
                viewMode: typeof args.viewMode === "string" ? (args.viewMode as SpecEmbedViewMode) : undefined,
                title: typeof args.title === "string" ? args.title : undefined,
                caption: typeof args.caption === "string" ? args.caption : undefined,
                config:
                    args.config && typeof args.config === "object" && !Array.isArray(args.config)
                        ? (args.config as Record<string, unknown>)
                        : undefined,
            };
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const specFacade = wt.sdk.spec(unitId);
                const embed = specFacade.addEmbed(embedInput);
                return {worktreeId: wtId, unitId, embed, lint: specFacade.lint(), diff: wt.diff()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-spec-link");
            try {
                const specFacade = createOffice(snapWs).spec(unitId);
                const embed = specFacade.addEmbed(embedInput);
                const seq = this.commitDocChildrenToHub(
                    unitId,
                    specFacade.unit.readModel().children ?? [],
                    "antigravity-mcp",
                    specFacade.unit.schemaVersion,
                );
                return {unitId, applied: true, seq, embed, lint: specFacade.lint()};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        if (name === "spec_lint") {
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                return {worktreeId: wtId, ...wt.sdk.spec(unitId).lint()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-spec-lint", {docIds: [unitId], sheetIds: []});
            try {
                return createOffice(snapWs).spec(unitId).lint();
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        if (name === "spec_signoff") {
            const signoffInput = {
                role: (typeof args.role === "string" ? args.role : "PM") as SpecSignoffRole,
                reviewer: typeof args.reviewer === "string" ? args.reviewer : undefined,
                status: (typeof args.status === "string" ? args.status : "pending") as SpecSignoffStatus,
                required: typeof args.required === "boolean" ? args.required : undefined,
                comment: typeof args.comment === "string" ? args.comment : undefined,
            };
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const specFacade = wt.sdk.spec(unitId);
                const signoff = specFacade.setSignoff(signoffInput);
                return {worktreeId: wtId, unitId, signoff, lint: specFacade.lint(), diff: wt.diff()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-spec-signoff", {docIds: [unitId], sheetIds: []});
            try {
                const specFacade = createOffice(snapWs).spec(unitId);
                const signoff = specFacade.setSignoff(signoffInput);
                const seq = this.commitDocChildrenToHub(
                    unitId,
                    specFacade.unit.readModel().children ?? [],
                    "antigravity-mcp",
                    specFacade.unit.schemaVersion,
                );
                return {unitId, applied: true, seq, signoff, lint: specFacade.lint()};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        if (name === "spec_sync_to_database") {
            const dbUnitId = typeof args.dbUnitId === "string" && args.dbUnitId.trim() ? args.dbUnitId.trim() : undefined;
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const specFacade = wt.sdk.spec(unitId);
                const result = specFacade.syncToDatabase(dbUnitId);
                return {worktreeId: wtId, unitId, ...result, lint: specFacade.lint(), diff: wt.diff()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-spec-sync-db");
            try {
                const specFacade = createOffice(snapWs).spec(unitId);
                const result = specFacade.syncToDatabase(dbUnitId);
                const seq = this.commitDocChildrenToHub(
                    unitId,
                    specFacade.unit.readModel().children ?? [],
                    "antigravity-mcp",
                    specFacade.unit.schemaVersion,
                );
                const dbUnit = snapWs.openUnit(result.dbUnitId);
                const dbSeq =
                    dbUnit instanceof DocUnit
                        ? this.commitDocChildrenToHub(
                              result.dbUnitId,
                              dbUnit.readModel().children ?? [],
                              "antigravity-mcp",
                              dbUnit.schemaVersion,
                          )
                        : undefined;
                return {unitId, applied: true, seq, dbSeq, ...result, lint: specFacade.lint()};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        if (name === "spec_generate_deck") {
            const slideUnitId =
                typeof args.slideUnitId === "string" && args.slideUnitId.trim() ? args.slideUnitId.trim() : undefined;
            const replace = Boolean(args.replace);
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const specFacade = wt.sdk.spec(unitId);
                const result = specFacade.generateDeck(slideUnitId, {replace});
                return {worktreeId: wtId, unitId, ...result, diff: wt.diff()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-spec-gen-deck");
            try {
                const specFacade = createOffice(snapWs).spec(unitId);
                const result = specFacade.generateDeck(slideUnitId, {replace});
                const slideUnit = snapWs.openUnit(result.slideUnitId);
                const slideSeq =
                    slideUnit instanceof DocUnit
                        ? this.commitDocChildrenToHub(
                              result.slideUnitId,
                              slideUnit.readModel().children ?? [],
                              "antigravity-mcp",
                              slideUnit.schemaVersion,
                          )
                        : undefined;
                const seq = this.commitDocChildrenToHub(
                    unitId,
                    specFacade.unit.readModel().children ?? [],
                    "antigravity-mcp",
                    specFacade.unit.schemaVersion,
                );
                this.syncWorkspaceProjectToMeta(snapWs, specFacade.getSpec().header.projectId);
                return {unitId, applied: true, seq, slideSeq, ...result};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        if (name === "spec_clarify") {
            const answer = typeof args.answer === "string" ? args.answer.trim() : "";
            const questionId = typeof args.questionId === "string" ? args.questionId : "";
            const targetId = typeof args.targetId === "string" ? args.targetId : undefined;
            const term = typeof args.term === "string" ? args.term : undefined;
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const specFacade = wt.sdk.spec(unitId);
                if (!answer) {
                    return {
                        worktreeId: wtId,
                        unitId,
                        readinessScore: specFacade.lint().readinessScore,
                        questions: specFacade.getClarificationQuestions(),
                    };
                }
                const result = specFacade.answerClarification({questionId, answer, targetId, term});
                return {worktreeId: wtId, unitId, ...result, diff: wt.diff()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-spec-clarify");
            try {
                const specFacade = createOffice(snapWs).spec(unitId);
                if (!answer) {
                    return {
                        unitId,
                        readinessScore: specFacade.lint().readinessScore,
                        questions: specFacade.getClarificationQuestions(),
                    };
                }
                const result = specFacade.answerClarification({questionId, answer, targetId, term});
                const seq = this.commitDocChildrenToHub(
                    unitId,
                    specFacade.unit.readModel().children ?? [],
                    "antigravity-mcp",
                    specFacade.unit.schemaVersion,
                );
                return {unitId, applied: true, seq, ...result};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        if (name === "spec_generate_flow_board") {
            const flowOpts = {
                boardUnitId:
                    typeof args.boardUnitId === "string" && args.boardUnitId.trim() ? args.boardUnitId.trim() : undefined,
                title: typeof args.title === "string" && args.title.trim() ? args.title.trim() : undefined,
                embedInSectionId:
                    typeof args.embedInSectionId === "string" && args.embedInSectionId.trim()
                        ? args.embedInSectionId.trim()
                        : undefined,
            };
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const specFacade = wt.sdk.spec(unitId);
                const result = specFacade.generateFlowBoard(flowOpts);
                return {
                    worktreeId: wtId,
                    unitId,
                    boardUnitId: result.boardUnitId,
                    nodeCount: result.nodeCount,
                    edgeCount: result.edgeCount,
                    embedId: result.embedId,
                    svgLength: result.svg.length,
                    diff: wt.diff(),
                };
            }
            const snapWs = this.snapshotServerWorkspace("mcp-spec-flow-board");
            try {
                const specFacade = createOffice(snapWs).spec(unitId);
                const result = specFacade.generateFlowBoard(flowOpts);
                const boardUnit = snapWs.openUnit(result.boardUnitId);
                const boardSeq =
                    boardUnit instanceof DocUnit
                        ? this.commitDocChildrenToHub(
                              result.boardUnitId,
                              boardUnit.readModel().children ?? [],
                              "antigravity-mcp",
                              boardUnit.schemaVersion,
                          )
                        : undefined;
                const seq = this.commitDocChildrenToHub(
                    unitId,
                    specFacade.unit.readModel().children ?? [],
                    "antigravity-mcp",
                    specFacade.unit.schemaVersion,
                );
                this.syncWorkspaceProjectToMeta(snapWs, specFacade.getSpec().header.projectId);
                return {
                    unitId,
                    applied: true,
                    seq,
                    boardSeq,
                    boardUnitId: result.boardUnitId,
                    nodeCount: result.nodeCount,
                    edgeCount: result.edgeCount,
                    embedId: result.embedId,
                    svgLength: result.svg.length,
                };
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        if (name === "board_add_sticky" || name === "board_add_mindmap_node" || name === "board_connect" || name === "board_auto_layout") {
            const applyBoardOp = (sdk: ReturnType<typeof createOffice>) => {
                if (name === "board_auto_layout") {
                    return {movedCount: sdk.board(unitId).autoLayout()};
                }
                if (name === "board_add_sticky") {
                    return sdk.board(unitId).addStickyNote({
                        label: String(args.label ?? "메모"),
                        x: typeof args.x === "number" ? args.x : undefined,
                        y: typeof args.y === "number" ? args.y : undefined,
                        fill: typeof args.fill === "string" ? args.fill : undefined,
                        stroke: typeof args.stroke === "string" ? args.stroke : undefined,
                    });
                }
                if (name === "board_add_mindmap_node") {
                    return sdk.board(unitId).addMindmapNode({
                        label: String(args.label ?? "토픽"),
                        parentId: typeof args.parentId === "string" ? args.parentId : undefined,
                        x: typeof args.x === "number" ? args.x : undefined,
                        y: typeof args.y === "number" ? args.y : undefined,
                        fill: typeof args.fill === "string" ? args.fill : undefined,
                        stroke: typeof args.stroke === "string" ? args.stroke : undefined,
                    });
                }
                return {
                    path: sdk
                        .board(unitId)
                        .connectNodes(
                            String(args.fromId ?? ""),
                            String(args.toId ?? ""),
                            typeof args.stroke === "string" ? args.stroke : "#4f46e5",
                        ),
                };
            };
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const res = applyBoardOp(wt.sdk);
                return {worktreeId: wtId, unitId, ...res, diff: wt.diff()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-board-op", {docIds: [unitId], sheetIds: []});
            try {
                const sdk = createOffice(snapWs);
                const res = applyBoardOp(sdk);
                const seq = this.commitDocChildrenToHub(unitId, sdk.board(unitId).unit.readModel().children ?? [], "antigravity-mcp");
                return {unitId, applied: true, seq, ...res};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        if (name === "office_list_plugins") {
            const snapWs = this.snapshotServerWorkspace("mcp-plugins");
            try {
                const sdk = createOffice(snapWs);
                return {plugins: sdk.listPlugins(), pluginTools: sdk.listPluginTools()};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        if (name === "bases_list_records") {
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                return {unitId, ...wt.sdk.bases(unitId)};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-bases-read");
            try {
                return {unitId, ...createOffice(snapWs).bases(unitId)};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        if (name === "bases_update_record") {
            const rowIndex = Math.max(1, Math.floor(Number(args.rowIndex ?? 1)));
            const applyBasesPatch = (sdk: ReturnType<typeof createOffice>) => {
                const dataset = sdk.bases(unitId);
                const sheet = sdk.sheet(unitId);
                const updatedCols: number[] = [];
                const setByRole = (role: "title" | "status" | "owner" | "start" | "end", val: unknown) => {
                    if (val === undefined) return;
                    const colDef = dataset.columns.find(c => c.role === role);
                    if (!colDef) return;
                    sheet.unit.setCell(rowIndex, colDef.col, {value: String(val), formula: ""});
                    updatedCols.push(colDef.col);
                };
                setByRole("title", args.title);
                setByRole("status", args.status);
                setByRole("owner", args.owner);
                setByRole("start", args.startDate);
                setByRole("end", args.endDate);
                if (typeof args.note === "string") {
                    sheet.unit.setCell(rowIndex, 0, {note: args.note});
                }
                return {updatedCols, records: sdk.bases(unitId).records};
            };
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const res = applyBasesPatch(wt.sdk);
                return {worktreeId: wtId, unitId, rowIndex, ...res, diff: wt.diff()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-bases-update");
            try {
                const sdk = createOffice(snapWs);
                const res = applyBasesPatch(sdk);
                const room = this.sheets.getOrCreate(unitId);
                const entries = sdk.sheet(unitId).unit.readRange({row: 0, column: 0, rowCount: 200, columnCount: 52, limit: 10_000});
                const ops = [];
                for (const e of entries) ops.push(...room.sheet.setCell(e.row, e.column, {...e.cell} as SparseCellPatch));
                this.sheets.submitOps(unitId, ops);
                return {unitId, applied: true, rowIndex, ...res};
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
            const seqKey = `${unitId}:${actor}`;
            const seq = (this.actorSeq.get(seqKey) ?? 0) + 1;
            this.actorSeq.set(seqKey, seq);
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

        // ── Non-Doc Domains: Workflow, Feature Flags, OpenAPI 3.1 ────────
        if (name === "workflow_get") {
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const wf = wt.sdk.workflow(unitId);
                return {worktreeId: wtId, unitId, spec: wf.getSpec(), topology: wf.topologicalOrder(), lint: wf.lint(), yaml: wf.exportPipelineYaml()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-wf-get", {docIds: [unitId], sheetIds: []});
            try {
                const wf = createOffice(snapWs).workflow(unitId);
                return {unitId, spec: wf.getSpec(), topology: wf.topologicalOrder(), lint: wf.lint(), yaml: wf.exportPipelineYaml()};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }
        if (name === "workflow_add_node" || name === "workflow_connect") {
            const applyWf = (sdk: ReturnType<typeof createOffice>) => {
                const wf = sdk.workflow(unitId);
                if (name === "workflow_add_node") {
                    const node = wf.addNode({
                        id: typeof args.id === "string" ? args.id : undefined,
                        type: (typeof args.type === "string" ? args.type : "action") as never,
                        label: String(args.label ?? "Step"),
                        x: typeof args.x === "number" ? args.x : undefined,
                        y: typeof args.y === "number" ? args.y : undefined,
                        config: args.config && typeof args.config === "object" && !Array.isArray(args.config) ? (args.config as Record<string, unknown>) : undefined,
                        secretRef: typeof args.secretRef === "string" ? args.secretRef : undefined,
                    });
                    return {wf, out: {node, lint: wf.lint()}};
                }
                const edge = wf.connect({
                    id: typeof args.id === "string" ? args.id : undefined,
                    fromNodeId: String(args.fromNodeId ?? ""),
                    toNodeId: String(args.toNodeId ?? ""),
                    fromPort: typeof args.fromPort === "string" ? args.fromPort : undefined,
                    toPort: typeof args.toPort === "string" ? args.toPort : undefined,
                    conditionLabel: typeof args.conditionLabel === "string" ? args.conditionLabel : undefined,
                });
                return {wf, out: {edge, topology: wf.topologicalOrder(), lint: wf.lint()}};
            };
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const {out} = applyWf(wt.sdk);
                return {worktreeId: wtId, unitId, ...out, diff: wt.diff()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-wf-edit", {docIds: [unitId], sheetIds: []});
            try {
                const {wf, out} = applyWf(createOffice(snapWs));
                const seq = this.commitDocChildrenToHub(unitId, wf.unit.readModel().children ?? [], "antigravity-mcp", wf.unit.schemaVersion);
                return {unitId, applied: true, seq, ...out};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }
        if (name === "flags_get" || name === "flags_evaluate") {
            const runRead = (sdk: ReturnType<typeof createOffice>) => {
                const fl = sdk.flags(unitId);
                if (name === "flags_get") return {spec: fl.getSpec(), lint: fl.lint()};
                return fl.evaluate(String(args.key ?? ""), {
                    env: typeof args.env === "string" ? args.env : undefined,
                    userId: typeof args.userId === "string" ? args.userId : undefined,
                    attributes: args.attributes && typeof args.attributes === "object" ? (args.attributes as Record<string, string | number | boolean>) : undefined,
                });
            };
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                return {worktreeId: wtId, unitId, ...runRead(wt.sdk)};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-flags-read", {docIds: [unitId], sheetIds: []});
            try {
                return {unitId, ...runRead(createOffice(snapWs))};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }
        if (name === "flags_upsert") {
            const input = {
                id: typeof args.id === "string" ? args.id : undefined,
                key: String(args.key ?? ""),
                description: typeof args.description === "string" ? args.description : undefined,
                enabled: typeof args.enabled === "boolean" ? args.enabled : undefined,
                rolloutPct: typeof args.rolloutPct === "number" ? args.rolloutPct : undefined,
                targeting: Array.isArray(args.targeting) ? (args.targeting as never) : undefined,
                envOverrides: args.envOverrides && typeof args.envOverrides === "object" ? (args.envOverrides as never) : undefined,
                owner: typeof args.owner === "string" ? args.owner : undefined,
            };
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const fl = wt.sdk.flags(unitId);
                const flag = fl.upsertFlag(input);
                return {worktreeId: wtId, unitId, flag, lint: fl.lint(), diff: wt.diff()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-flags-edit", {docIds: [unitId], sheetIds: []});
            try {
                const fl = createOffice(snapWs).flags(unitId);
                const flag = fl.upsertFlag(input);
                const seq = this.commitDocChildrenToHub(unitId, fl.unit.readModel().children ?? [], "antigravity-mcp", fl.unit.schemaVersion);
                return {unitId, applied: true, seq, flag, lint: fl.lint()};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }
        if (name === "api_get") {
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const api = wt.sdk.api(unitId);
                return {worktreeId: wtId, unitId, spec: api.getSpec(), lint: api.lint(), openapi: api.exportOpenApi()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-api-get", {docIds: [unitId], sheetIds: []});
            try {
                const api = createOffice(snapWs).api(unitId);
                return {unitId, spec: api.getSpec(), lint: api.lint(), openapi: api.exportOpenApi()};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }
        if (name === "api_upsert_endpoint" || name === "api_upsert_schema") {
            const applyApi = (sdk: ReturnType<typeof createOffice>) => {
                const api = sdk.api(unitId);
                if (name === "api_upsert_endpoint") {
                    const endpoint = api.upsertEndpoint({
                        id: typeof args.id === "string" ? args.id : undefined,
                        method: (typeof args.method === "string" ? args.method : "GET") as never,
                        path: String(args.path ?? "/"),
                        summary: typeof args.summary === "string" ? args.summary : undefined,
                        auth: typeof args.auth === "string" ? (args.auth as never) : undefined,
                        requestSchema: args.requestSchema && typeof args.requestSchema === "object" ? (args.requestSchema as Record<string, unknown>) : undefined,
                        responseSchema: args.responseSchema && typeof args.responseSchema === "object" ? (args.responseSchema as Record<string, unknown>) : undefined,
                        deprecated: typeof args.deprecated === "boolean" ? args.deprecated : undefined,
                    });
                    return {api, out: {endpoint, lint: api.lint()}};
                }
                const schema = api.upsertSchema({
                    id: typeof args.id === "string" ? args.id : undefined,
                    name: String(args.name ?? "Model"),
                    fields: Array.isArray(args.fields) ? (args.fields as never) : [],
                });
                return {api, out: {schema, lint: api.lint()}};
            };
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const {out} = applyApi(wt.sdk);
                return {worktreeId: wtId, unitId, ...out, diff: wt.diff()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-api-edit", {docIds: [unitId], sheetIds: []});
            try {
                const {api, out} = applyApi(createOffice(snapWs));
                const seq = this.commitDocChildrenToHub(unitId, api.unit.readModel().children ?? [], "antigravity-mcp", api.unit.schemaVersion);
                return {unitId, applied: true, seq, ...out};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        // ── Non-Doc Domains Part 2: Timeline, Diagram, Dashboard ─────────
        if (name === "timeline_get") {
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const tl = wt.sdk.timeline(unitId);
                return {worktreeId: wtId, unitId, spec: tl.getSpec(), srt: tl.exportSrt(), lint: tl.lint()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-tl-get", {docIds: [unitId], sheetIds: []});
            try {
                const tl = createOffice(snapWs).timeline(unitId);
                return {unitId, spec: tl.getSpec(), srt: tl.exportSrt(), lint: tl.lint()};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }
        if (name === "timeline_add_clip" || name === "timeline_add_marker") {
            const applyTl = (sdk: ReturnType<typeof createOffice>) => {
                const tl = sdk.timeline(unitId);
                if (name === "timeline_add_clip") {
                    const trackId = String(args.trackId ?? "track-video-1");
                    if (!tl.getSpec().tracks.some(t => t.id === trackId)) {
                        tl.addTrack({id: trackId, kind: (typeof args.trackKind === "string" ? args.trackKind : "video") as never, name: trackId});
                    }
                    const clip = tl.addClip({
                        id: typeof args.id === "string" ? args.id : undefined,
                        trackId,
                        label: String(args.label ?? "Clip"),
                        startMs: Number(args.startMs ?? 0),
                        durationMs: Number(args.durationMs ?? 3000),
                        text: typeof args.text === "string" ? args.text : undefined,
                        sourceUrl: typeof args.sourceUrl === "string" ? args.sourceUrl : undefined,
                        color: typeof args.color === "string" ? args.color : undefined,
                    });
                    return {tl, out: {clip, lint: tl.lint()}};
                }
                const marker = tl.addMarker({
                    id: typeof args.id === "string" ? args.id : undefined,
                    timeMs: Number(args.timeMs ?? 0),
                    label: String(args.label ?? "Marker"),
                    note: typeof args.note === "string" ? args.note : undefined,
                    color: typeof args.color === "string" ? args.color : undefined,
                });
                return {tl, out: {marker, lint: tl.lint()}};
            };
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const {out} = applyTl(wt.sdk);
                return {worktreeId: wtId, unitId, ...out, diff: wt.diff()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-tl-edit", {docIds: [unitId], sheetIds: []});
            try {
                const {tl, out} = applyTl(createOffice(snapWs));
                const seq = this.commitDocChildrenToHub(unitId, tl.unit.readModel().children ?? [], "antigravity-mcp", tl.unit.schemaVersion);
                return {unitId, applied: true, seq, ...out};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }
        if (name === "diagram_get") {
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const diag = wt.sdk.diagram(unitId);
                return {worktreeId: wtId, unitId, spec: diag.getSpec(), mermaid: diag.exportMermaid(), lint: diag.lint()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-diag-get", {docIds: [unitId], sheetIds: []});
            try {
                const diag = createOffice(snapWs).diagram(unitId);
                return {unitId, spec: diag.getSpec(), mermaid: diag.exportMermaid(), lint: diag.lint()};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }
        if (name === "diagram_add_node" || name === "diagram_connect") {
            const applyDiag = (sdk: ReturnType<typeof createOffice>) => {
                const diag = sdk.diagram(unitId);
                if (name === "diagram_add_node") {
                    const node = diag.addNode({
                        id: typeof args.id === "string" ? args.id : undefined,
                        label: String(args.label ?? "Node"),
                        shape: typeof args.shape === "string" ? (args.shape as never) : undefined,
                        group: typeof args.group === "string" ? args.group : undefined,
                        x: typeof args.x === "number" ? args.x : undefined,
                        y: typeof args.y === "number" ? args.y : undefined,
                    });
                    return {diag, out: {node, mermaid: diag.exportMermaid(), lint: diag.lint()}};
                }
                const edge = diag.connect({
                    id: typeof args.id === "string" ? args.id : undefined,
                    fromNodeId: String(args.fromNodeId ?? ""),
                    toNodeId: String(args.toNodeId ?? ""),
                    label: typeof args.label === "string" ? args.label : undefined,
                    style: typeof args.style === "string" ? (args.style as never) : undefined,
                });
                return {diag, out: {edge, mermaid: diag.exportMermaid(), lint: diag.lint()}};
            };
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const {out} = applyDiag(wt.sdk);
                return {worktreeId: wtId, unitId, ...out, diff: wt.diff()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-diag-edit", {docIds: [unitId], sheetIds: []});
            try {
                const {diag, out} = applyDiag(createOffice(snapWs));
                const seq = this.commitDocChildrenToHub(unitId, diag.unit.readModel().children ?? [], "antigravity-mcp", diag.unit.schemaVersion);
                return {unitId, applied: true, seq, ...out};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }
        if (name === "dashboard_get") {
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const dash = wt.sdk.dashboard(unitId);
                return {worktreeId: wtId, unitId, header: dash.getSpec().header, widgets: dash.resolveWidgets(), lint: dash.lint()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-dash-get");
            try {
                const dash = createOffice(snapWs).dashboard(unitId);
                return {unitId, header: dash.getSpec().header, widgets: dash.resolveWidgets(), lint: dash.lint()};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }
        if (name === "dashboard_upsert_widget" || name === "dashboard_remove_widget") {
            const applyDash = (sdk: ReturnType<typeof createOffice>) => {
                const dash = sdk.dashboard(unitId);
                if (name === "dashboard_upsert_widget") {
                    const widget = dash.upsertWidget({
                        id: typeof args.id === "string" ? args.id : undefined,
                        kind: (typeof args.kind === "string" ? args.kind : "kpi") as never,
                        title: String(args.title ?? "Metric"),
                        colSpan: typeof args.colSpan === "number" ? args.colSpan : undefined,
                        value: typeof args.value === "string" ? args.value : undefined,
                        delta: typeof args.delta === "string" ? args.delta : undefined,
                        sourceUnitId: typeof args.sourceUnitId === "string" ? args.sourceUnitId : undefined,
                        sourceRef: typeof args.sourceRef === "string" ? args.sourceRef : undefined,
                        data: Array.isArray(args.data) ? (args.data as never) : undefined,
                        statusTone: typeof args.statusTone === "string" ? (args.statusTone as never) : undefined,
                    });
                    return {dash, out: {widget, widgets: dash.resolveWidgets(), lint: dash.lint()}};
                }
                const removed = dash.removeWidget(String(args.widgetId ?? ""));
                return {dash, out: {removed, lint: dash.lint()}};
            };
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const {out} = applyDash(wt.sdk);
                return {worktreeId: wtId, unitId, ...out, diff: wt.diff()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-dash-edit");
            try {
                const {dash, out} = applyDash(createOffice(snapWs));
                const seq = this.commitDocChildrenToHub(unitId, dash.unit.readModel().children ?? [], "antigravity-mcp", dash.unit.schemaVersion);
                return {unitId, applied: true, seq, ...out};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        // ── Non-Doc Domains Part 3: Design, Issue Tracker, Schedule ──────
        if (name === "design_get") {
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const des = wt.sdk.design(unitId);
                return {worktreeId: wtId, unitId, spec: des.getSpec(), cssTokens: des.exportCssTokens(), svg: des.exportSvg(), lint: des.lint()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-design-get", {docIds: [unitId], sheetIds: []});
            try {
                const des = createOffice(snapWs).design(unitId);
                return {unitId, spec: des.getSpec(), cssTokens: des.exportCssTokens(), svg: des.exportSvg(), lint: des.lint()};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }
        if (name === "design_add_frame" || name === "design_add_layer") {
            const applyDesign = (sdk: ReturnType<typeof createOffice>) => {
                const des = sdk.design(unitId);
                if (name === "design_add_frame") {
                    const frame = des.addFrame({
                        id: typeof args.id === "string" ? args.id : undefined,
                        name: String(args.name ?? "Frame"),
                        x: typeof args.x === "number" ? args.x : undefined,
                        y: typeof args.y === "number" ? args.y : undefined,
                        width: typeof args.width === "number" ? args.width : undefined,
                        height: typeof args.height === "number" ? args.height : undefined,
                        background: typeof args.background === "string" ? args.background : undefined,
                    });
                    return {des, out: {frame, lint: des.lint()}};
                }
                const layer = des.addLayer({
                    id: typeof args.id === "string" ? args.id : undefined,
                    frameId: String(args.frameId ?? ""),
                    kind: typeof args.kind === "string" ? (args.kind as never) : undefined,
                    name: String(args.name ?? "Layer"),
                    x: typeof args.x === "number" ? args.x : undefined,
                    y: typeof args.y === "number" ? args.y : undefined,
                    width: typeof args.width === "number" ? args.width : undefined,
                    height: typeof args.height === "number" ? args.height : undefined,
                    fill: typeof args.fill === "string" ? args.fill : undefined,
                    text: typeof args.text === "string" ? args.text : undefined,
                    radius: typeof args.radius === "number" ? args.radius : undefined,
                });
                return {des, out: {layer, lint: des.lint()}};
            };
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const {out} = applyDesign(wt.sdk);
                return {worktreeId: wtId, unitId, ...out, diff: wt.diff()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-design-edit", {docIds: [unitId], sheetIds: []});
            try {
                const {des, out} = applyDesign(createOffice(snapWs));
                const seq = this.commitDocChildrenToHub(unitId, des.unit.readModel().children ?? [], "antigravity-mcp", des.unit.schemaVersion);
                return {unitId, applied: true, seq, ...out};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }
        if (name === "issue_get") {
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const iss = wt.sdk.issue(unitId);
                return {worktreeId: wtId, unitId, spec: iss.getSpec(), markdown: iss.exportMarkdown(), lint: iss.lint()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-issue-get", {docIds: [unitId], sheetIds: []});
            try {
                const iss = createOffice(snapWs).issue(unitId);
                return {unitId, spec: iss.getSpec(), markdown: iss.exportMarkdown(), lint: iss.lint()};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }
        if (name === "issue_upsert" || name === "issue_move_status") {
            const applyIssue = (sdk: ReturnType<typeof createOffice>) => {
                const iss = sdk.issue(unitId);
                if (name === "issue_upsert") {
                    const issue = iss.upsertIssue({
                        id: typeof args.id === "string" ? args.id : undefined,
                        key: typeof args.key === "string" ? args.key : undefined,
                        title: String(args.title ?? "New Issue"),
                        status: typeof args.status === "string" ? (args.status as never) : undefined,
                        priority: typeof args.priority === "string" ? (args.priority as never) : undefined,
                        assignee: typeof args.assignee === "string" ? args.assignee : undefined,
                        sprintId: typeof args.sprintId === "string" ? args.sprintId : undefined,
                        labels: Array.isArray(args.labels) ? args.labels.map(String) : undefined,
                        points: typeof args.points === "number" ? args.points : undefined,
                        blockedBy: typeof args.blockedBy === "string" ? args.blockedBy : undefined,
                        description: typeof args.description === "string" ? args.description : undefined,
                    });
                    return {iss, out: {issue, lint: iss.lint()}};
                }
                const issue = iss.moveStatus(String(args.issueId ?? ""), (typeof args.status === "string" ? args.status : "todo") as never);
                return {iss, out: {issue, lint: iss.lint()}};
            };
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const {out} = applyIssue(wt.sdk);
                return {worktreeId: wtId, unitId, ...out, diff: wt.diff()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-issue-edit", {docIds: [unitId], sheetIds: []});
            try {
                const {iss, out} = applyIssue(createOffice(snapWs));
                const seq = this.commitDocChildrenToHub(unitId, iss.unit.readModel().children ?? [], "antigravity-mcp", iss.unit.schemaVersion);
                return {unitId, applied: true, seq, ...out};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }
        if (name === "schedule_get") {
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const sch = wt.sdk.schedule(unitId);
                return {worktreeId: wtId, unitId, spec: sch.getSpec(), ics: sch.exportIcs(), lint: sch.lint()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-schedule-get", {docIds: [unitId], sheetIds: []});
            try {
                const sch = createOffice(snapWs).schedule(unitId);
                return {unitId, spec: sch.getSpec(), ics: sch.exportIcs(), lint: sch.lint()};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }
        if (name === "schedule_upsert_item" || name === "schedule_remove_item") {
            const applySchedule = (sdk: ReturnType<typeof createOffice>) => {
                const sch = sdk.schedule(unitId);
                if (name === "schedule_upsert_item") {
                    const item = sch.upsertItem({
                        id: typeof args.id === "string" ? args.id : undefined,
                        title: String(args.title ?? "Schedule Item"),
                        kind: typeof args.kind === "string" ? (args.kind as never) : undefined,
                        startDate: String(args.startDate ?? "2026-12-07"),
                        endDate: typeof args.endDate === "string" ? args.endDate : undefined,
                        owner: typeof args.owner === "string" ? args.owner : undefined,
                        track: typeof args.track === "string" ? args.track : undefined,
                        color: typeof args.color === "string" ? args.color : undefined,
                        progress: typeof args.progress === "number" ? args.progress : undefined,
                        dependsOn: typeof args.dependsOn === "string" ? args.dependsOn : undefined,
                        notes: typeof args.notes === "string" ? args.notes : undefined,
                    });
                    return {sch, out: {item, lint: sch.lint()}};
                }
                const removed = sch.removeItem(String(args.itemId ?? ""));
                return {sch, out: {removed, lint: sch.lint()}};
            };
            if (wtId) {
                const wt = this.worktrees.get(wtId);
                if (!wt) throw new Error(`Worktree not found: ${wtId}`);
                const {out} = applySchedule(wt.sdk);
                return {worktreeId: wtId, unitId, ...out, diff: wt.diff()};
            }
            const snapWs = this.snapshotServerWorkspace("mcp-schedule-edit", {docIds: [unitId], sheetIds: []});
            try {
                const {sch, out} = applySchedule(createOffice(snapWs));
                const seq = this.commitDocChildrenToHub(unitId, sch.unit.readModel().children ?? [], "antigravity-mcp", sch.unit.schemaVersion);
                return {unitId, applied: true, seq, ...out};
            } finally {
                snapWs.dispose({discardHistory: true});
            }
        }

        throw new Error(`Unknown or unauthorized tool: ${name}`);
    }
}
