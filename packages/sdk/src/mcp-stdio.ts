import {existsSync, mkdirSync, readFileSync, writeFileSync} from "node:fs";
import {dirname, resolve} from "node:path";
import type {Readable, Writable} from "node:stream";
import {DocUnit, SheetUnit, Workspace} from "@barocss/office-core";
import {migrateWorkspaceSnapshot} from "@barocss/office-schemas";
import type {ProjectStatus} from "@barocss/office-schemas";
import type {NodeJSON, SparseCellPatch} from "@barocss/doc-sync";
import {createOffice} from "./facade.js";
import {discoverMcpTools, resolveExposedMcpTools} from "./mcp-discovery.js";
import type {DiscoverToolsQuery, McpToolDefinition} from "./mcp-discovery.js";
import {buildProjectContextBundle} from "./spec.js";
import type {
    SpecAcceptanceCriterion,
    SpecEmbedTargetKind,
    SpecEmbedViewMode,
    SpecReqPriority,
    SpecReqStatus,
    SpecSignoffRole,
    SpecSignoffStatus,
    SpecTemplateKind,
} from "./spec.js";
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
    version: 1 | 2;
    units: Array<
        | {
              id: string;
              kind:
                  | "doc"
                  | "slide"
                  | "board"
                  | "form"
                  | "database"
                  | "notebook"
                  | "spec"
                  | "workflow"
                  | "flags"
                  | "api"
                  | "timeline"
                  | "diagram"
                  | "dashboard"
                  | "design"
                  | "issue"
                  | "schedule";
              title: string;
              schemaVersion?: string;
              children: NodeJSON[];
          }
        | {id: string; kind: "sheet"; title: string; schemaVersion?: string; cells: Array<{row: number; col: number; cell: Record<string, unknown>}>}
    >;
}

const LOCAL_MCP_TOOLS = [
    {
        name: "workspace_list",
        description: "List all collaborative units (Docs, Sheets, Slides, Boards, Forms, Databases, Notebooks, Specs, Workflows, Flags, API Specs, Timelines, Diagrams, Dashboards, Designs, Issues, Schedules) plus pending Worktrees.",
        inputSchema: {type: "object", properties: {}},
    },
    {
        name: "unit_create",
        description: "Create a new collaborative unit in the standalone workspace.",
        inputSchema: {
            type: "object",
            required: ["id", "kind"],
            properties: {
                id: {type: "string"},
                kind: {
                    type: "string",
                    enum: ["doc", "sheet", "slide", "board", "form", "database", "notebook", "spec", "workflow", "flags", "api", "timeline", "diagram", "dashboard", "design", "issue", "schedule"],
                },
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
                        },
                    },
                },
            },
        },
    },
    {
        name: "form_submit_response",
        description: "Submit a structured response to a Form, appending a new row into its linked SheetUnit and syncing cross-unit bindings.",
        inputSchema: {
            type: "object",
            required: ["unitId", "answers"],
            properties: {
                unitId: {type: "string"},
                worktreeId: {type: "string"},
                answers: {type: "object"},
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
    {
        name: "wiki_graph",
        description: "Inspect the Office Wiki knowledge graph across all Docs units: page hierarchy, [[wikilinks]], bidirectional backlinks, and broken links.",
        inputSchema: {type: "object", properties: {worktreeId: {type: "string"}}},
    },
    {
        name: "wiki_create_page",
        description: "Create a new Wiki page (DocUnit) with optional parent [[wikilink]], body markdown, and outgoing [[links]].",
        inputSchema: {
            type: "object",
            required: ["unitId", "title"],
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
        description: "Update a Bases tracker record by 1-based rowIndex (e.g. change status, owner, startDate, endDate, or note without computing raw cell letters).",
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
        name: "automation_list",
        description: "List workspace event automation rules and recent execution logs.",
        inputSchema: {
            type: "object",
            properties: {logLimit: {type: "number"}},
        },
    },
    {
        name: "automation_create",
        description: "Create a declarative workspace automation rule triggered by form.submitted, db.record_updated, sheet.cell_changed, or manual events.",
        inputSchema: {
            type: "object",
            required: ["name", "trigger", "actions"],
            properties: {
                name: {type: "string"},
                trigger: {type: "object"},
                actions: {type: "array"},
                enabled: {type: "boolean"},
            },
        },
    },
    {
        name: "automation_run",
        description: "Execute an automation rule by ruleId or emit a workspace trigger event with payload.",
        inputSchema: {
            type: "object",
            properties: {
                ruleId: {type: "string"},
                triggerKind: {type: "string"},
                payload: {type: "object"},
            },
        },
    },
    {
        name: "project_list",
        description: "List workspace Projects (with status, owner, targetRelease, primarySpecId, and linked units).",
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
];

const LOCAL_MCP_PROMPTS: Array<{
    name: string;
    description: string;
    arguments?: Array<{name: string; description: string; required?: boolean}>;
    render: (args: Record<string, string>) => string;
}> = [
    {
        name: "office-weekly-report",
        description: "시트 실적을 읽어 주간 임원 보고서(Docs)와 발표 자료(Slides)를 Worktree로 안전하게 생성합니다.",
        arguments: [{name: "sheetId", description: "원본 매출/지표 시트 ID (예: sheet-q4-rev)", required: false}],
        render: a =>
            `Use BaroCSS Office MCP tools to prepare a weekly executive report from sheet "${a.sheetId || "sheet-q4-rev"}":\n` +
            `1. Call office_context_pack and sheet_read_range to inspect the latest numbers.\n` +
            `2. Create an isolated worktree via worktree_create.\n` +
            `3. Append a concise executive summary to the main Doc using {{${a.sheetId || "sheet-q4-rev"}!B5:currency}} live bindings and call office_sync_bindings.\n` +
            `4. Run office_lint and office_render_preview before calling worktree_merge.`,
    },
    {
        name: "office-audit-sheet",
        description: "시트의 수식 오류(#REF!/#DIV/0!/#CYCLE!), 데이터 유효성 위반, 누락 헤더를 전수 점검합니다.",
        arguments: [{name: "unitId", description: "감사할 시트 ID", required: false}],
        render: a =>
            `Audit sheet "${a.unitId || "sheet-q4-rev"}" using office_lint and sheet_read_range. Report any formula errors, validation violations, or suspicious outliers, and propose fixes inside a worktree.`,
    },
    {
        name: "office-sprint-plan",
        description: "Bases 스프린트 트래커 시트를 분석해 상태·일정 충돌을 정리하고 타임라인 일정을 업데이트합니다.",
        arguments: [{name: "unitId", description: "Bases 트래커 시트 ID", required: false}],
        render: a =>
            `Call bases_list_records on "${a.unitId || "sheet-sprint-kanban"}". Summarize items by status (Kanban) and timeline dates (Gantt), flag overloaded owners, and use bases_update_record inside a worktree to rebalance dates.`,
    },
    {
        name: "office-wiki-organize",
        description: "Wiki 지식 그래프와 백링크를 분석해 깨진 [[위키링크]]를 찾고 허브 인덱스 페이지를 정리합니다.",
        render: () =>
            `Call wiki_graph to inspect all Wiki pages, outgoing [[wikilinks]], backlinks, and brokenLinks. Create any missing referenced pages with wiki_create_page and summarize the knowledge tree.`,
    },
    {
        name: "office-mindmap-roadmap",
        description: "주제를 기반으로 Boards 마인드맵을 생성하고 board_auto_layout으로 깔끔하게 정렬합니다.",
        arguments: [{name: "topic", description: "마인드맵 중심 주제", required: true}],
        render: a =>
            `Create a structured mindmap for "${a.topic || "2026 Product Roadmap"}" using board_add_mindmap_node (branching child nodes via parentId), add 2 summary sticky notes via board_add_sticky, and run board_auto_layout.`,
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
    const raw = JSON.parse(readFileSync(abs, "utf8")) as SerializedWorkspaceFile;
    const data = migrateWorkspaceSnapshot(raw).snapshot;
    for (const u of data.units ?? []) {
        if (u.kind === "sheet") {
            const sheet = ws.createUnit({id: u.id, kind: "sheet", title: u.title}) as SheetUnit;
            for (const c of u.cells ?? []) {
                sheet.setCell(c.row, c.col, {...(c.cell as SparseCellPatch)});
            }
        } else {
            const doc = ws.createUnit({id: u.id, kind: u.kind, title: u.title}) as DocUnit;
            if (Array.isArray(u.children) && u.children.length > 0) {
                const curLen = doc.readModel().children?.length ?? 0;
                doc.edit([
                    {op: "insert", at: [0], content: structuredClone(u.children)},
                    ...(curLen > 0 ? [{op: "delete" as const, at: [u.children.length], count: curLen}] : []),
                ]);
            }
        }
    }
    return ws;
}

export function saveWorkspaceToFile(ws: Workspace, filePath: string): void {
    const abs = resolve(filePath);
    mkdirSync(dirname(abs), {recursive: true});
    const out: SerializedWorkspaceFile = {version: 2, units: []};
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
                schemaVersion: meta.schemaVersion,
                cells: entries.map(e => ({row: e.row, col: e.column, cell: {...e.cell}})),
            });
        } else if (u instanceof DocUnit) {
            out.units.push({
                id: meta.id,
                kind: meta.kind as "doc" | "slide" | "board" | "form" | "database" | "notebook" | "spec" | "workflow" | "flags" | "api" | "timeline" | "diagram" | "dashboard" | "design" | "issue" | "schedule",
                title: meta.title,
                schemaVersion: meta.schemaVersion,
                children: structuredClone(u.readModel().children ?? []),
            });
        }
    }
    writeFileSync(abs, JSON.stringify(out, null, 2) + "\n", "utf8");
}

export const LOCAL_MCP_TOOL_COUNT = LOCAL_MCP_TOOLS.length;

/**
 * In-process MCP JSON-RPC 2.0 handler operating either on a standalone Workspace (with optional file persistence)
 * or proxying directly to a live DocOffice HTTP/SSE server.
 *
 * Supports Progressive Disclosure via `toolset`:
 *  - `"compact"` (recommended for LLMs): exposes only 5 core/meta tools (`office_discover_tools`, `office_invoke`, `office_batch`, `workspace_list`, `office_context_pack`)
 *  - `"full"` (default for programmatic usage): exposes all built-in tools + discovery meta-tools
 *  - `"sheets,collab"` (comma-separated domains): exposes discovery meta-tools + selected domains
 */
export function resolveRemoteMcpEndpoint(serverUrl: string): string {
    const clean = serverUrl.trim().replace(/\/+$/, "");
    if (/\/mcp$/i.test(clean)) return clean;
    return `${clean}/api/mcp`;
}

export class OfficeStdioMcpHandler {
    private readonly serverUrl?: string;
    private readonly token?: string;
    private readonly filePath?: string;
    private readonly workspace?: Workspace;
    private readonly toolset?: string;
    private readonly worktrees = new Map<string, OfficeWorktree>();

    constructor(options: {
        serverUrl?: string;
        token?: string;
        filePath?: string;
        workspace?: Workspace;
        toolset?: string;
    }) {
        this.serverUrl = options.serverUrl?.trim().replace(/\/+$/, "");
        this.token = options.token?.trim() || undefined;
        this.filePath = options.filePath;
        this.toolset = options.toolset;
        if (!this.serverUrl) {
            this.workspace = options.workspace ?? (options.filePath ? loadWorkspaceFromFile(options.filePath) : new Workspace({actor: "stdio_mcp"}));
        }
    }

    private getFullCatalog(): McpToolDefinition[] {
        const pluginTools: McpToolDefinition[] = this.workspace
            ? createOffice(this.workspace)
                  .listPluginTools()
                  .map(pt => ({
                      name: pt.name,
                      description: `[plugin:${pt.plugin}] ${pt.description}`,
                      inputSchema: (pt.inputSchema as Record<string, unknown>) ?? {type: "object", properties: {}},
                  }))
            : [];
        return [...LOCAL_MCP_TOOLS, ...pluginTools];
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
            const endpoint = resolveRemoteMcpEndpoint(this.serverUrl);
            const sep = endpoint.includes("?") ? "&" : "?";
            const qs = this.toolset ? `${sep}toolset=${encodeURIComponent(this.toolset)}` : "";
            const headers: Record<string, string> = {"content-type": "application/json"};
            if (this.token) headers.authorization = `Bearer ${this.token}`;
            const res = await fetch(`${endpoint}${qs}`, {
                method: "POST",
                headers,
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
                    serverInfo: {name: "barocss-office-stdio-mcp", version: "2.1.0"},
                    capabilities: {tools: {}, resources: {}, prompts: {}},
                },
            };
        }
        if (req.method === "resources/list") {
            const ws = this.workspace;
            const sdk = ws ? createOffice(ws) : null;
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
            for (const u of sdk?.listUnits() ?? []) {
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
            for (const proj of ws?.listProjects() ?? []) {
                resources.push({
                    uri: `office://project/${proj.id}/bundle`,
                    name: `Project Bundle: ${proj.key} · ${proj.name}`,
                    description: `Aggregated Project Context Bundle (Constitution, Non-Goals, Specs, Readiness, linked 6-App assets) for project ${proj.id}`,
                    mimeType: "text/markdown",
                });
            }
            return {jsonrpc: "2.0", id, result: {resources}};
        }
        if (req.method === "resources/read") {
            const ws = this.workspace;
            if (!ws) return {jsonrpc: "2.0", id, error: {code: -32603, message: "Workspace not initialized"}};
            const sdk = createOffice(ws);
            const uri = String(req.params?.uri ?? "");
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
                if (!ws.getProject(projectId)) {
                    return {jsonrpc: "2.0", id, error: {code: -32602, message: `Project not found: ${projectId}`}};
                }
                const bundle = buildProjectContextBundle(ws, projectId);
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
                    const meta = ws.getUnitMeta(unitId);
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
                const meta = ws.getUnitMeta(unitId);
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
                const meta = ws.getUnitMeta(unitId);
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
        }
        if (req.method === "prompts/list") {
            return {
                jsonrpc: "2.0",
                id,
                result: {
                    prompts: LOCAL_MCP_PROMPTS.map(p => ({
                        name: p.name,
                        description: p.description,
                        arguments: p.arguments ?? [],
                    })),
                },
            };
        }
        if (req.method === "prompts/get") {
            const pName = String(req.params?.name ?? "");
            const pArgs = (req.params?.arguments ?? {}) as Record<string, string>;
            const found = LOCAL_MCP_PROMPTS.find(p => p.name === pName);
            if (!found) return {jsonrpc: "2.0", id, error: {code: -32602, message: `Unknown prompt: ${pName}`}};
            return {
                jsonrpc: "2.0",
                id,
                result: {
                    description: found.description,
                    messages: [{role: "user", content: {type: "text", text: found.render(pArgs)}}],
                },
            };
        }
        if (req.method === "tools/list") {
            return {jsonrpc: "2.0", id, result: {tools: resolveExposedMcpTools(this.getFullCatalog(), this.toolset)}};
        }
        if (req.method === "tools/call") {
            const name = String(req.params?.name ?? "");
            const args = (req.params?.arguments ?? {}) as Record<string, unknown>;
            try {
                const payload = await this.executeLocalTool(name, args);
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

    private async executeLocalTool(name: string, args: Record<string, unknown>): Promise<unknown> {
        const ws = this.workspace;
        if (!ws) throw new Error("Standalone workspace not initialized");
        const sdk = createOffice(ws);

        if (name === "office_discover_tools") {
            return discoverMcpTools(this.getFullCatalog(), {
                query: typeof args.query === "string" ? args.query : undefined,
                category: typeof args.category === "string" ? args.category : undefined,
                includeSchema: typeof args.includeSchema === "boolean" ? args.includeSchema : true,
                limit: typeof args.limit === "number" ? args.limit : undefined,
            } satisfies DiscoverToolsQuery);
        }
        if (name === "office_invoke") {
            const targetTool = String(args.tool ?? "").trim();
            if (!targetTool || targetTool === "office_invoke") {
                throw new Error("tool name is required (and cannot recursively call office_invoke)");
            }
            const targetArgs =
                args.arguments && typeof args.arguments === "object"
                    ? (args.arguments as Record<string, unknown>)
                    : {};
            return await this.executeLocalTool(targetTool, targetArgs);
        }

        if (name === "workspace_list") {
            return {units: sdk.listUnits(), pendingWorktrees: this.worktrees.size};
        }
        if (name === "unit_create") {
            const id = String(args.id ?? "");
            const kind = args.kind as "doc" | "sheet" | "slide" | "board" | "form" | "database" | "notebook" | "spec" | "workflow" | "flags" | "api" | "timeline" | "diagram" | "dashboard" | "design" | "issue" | "schedule";
            if (!id || !["doc", "sheet", "slide", "board", "form", "database", "notebook", "spec", "workflow", "flags", "api", "timeline", "diagram", "dashboard", "design", "issue", "schedule"].includes(kind)) {
                throw new Error("id and valid kind are required");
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
            const results: Array<{index: number; tool: string; result: unknown}> = [];
            for (let i = 0; i < steps.length; i++) {
                const step = steps[i];
                if (!step.tool || step.tool === "office_batch") throw new Error(`Invalid batch step at ${i}`);
                results.push({index: i, tool: step.tool, result: await this.executeLocalTool(step.tool, step.arguments ?? {})});
            }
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

        if (name === "collab_claim_lease") {
            const targetUnitId = String(args.unitId ?? "");
            if (!targetUnitId) throw new Error("unitId is required");
            return targetSdk.collab.claimLease({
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
                    ? targetSdk.collab.releaseLease(args.leaseId)
                    : targetSdk.collab.releaseLease({
                          unitId: targetUnitId,
                          actor: String(args.actor ?? ""),
                          scope: typeof args.scope === "string" ? args.scope : undefined,
                      });
            return {released};
        }
        if (name === "collab_list_leases") {
            const targetUnitId = typeof args.unitId === "string" && args.unitId ? args.unitId : undefined;
            return {leases: targetSdk.collab.listLeases(targetUnitId)};
        }
        if (name === "collab_add_comment") {
            const targetUnitId = String(args.unitId ?? "");
            if (!targetUnitId) throw new Error("unitId is required");
            const comment = targetSdk.collab.addComment({
                unitId: targetUnitId,
                target: String(args.target ?? "document"),
                author: String(args.author ?? "ai-agent"),
                body: String(args.body ?? ""),
            });
            return {comment};
        }
        if (name === "collab_list_comments") {
            const targetUnitId = typeof args.unitId === "string" && args.unitId ? args.unitId : undefined;
            const comments = targetSdk.collab.listComments({
                unitId: targetUnitId,
                status: args.status === "open" || args.status === "resolved" ? args.status : undefined,
                mention: typeof args.mention === "string" ? args.mention : undefined,
            });
            return {comments};
        }
        if (name === "collab_resolve_comment") {
            const commentId = String(args.commentId ?? "");
            const resolvedBy = String(args.resolvedBy ?? "ai-agent");
            if (typeof args.replyBody === "string" && args.replyBody.trim()) {
                targetSdk.collab.replyComment(commentId, {author: resolvedBy, body: args.replyBody.trim()});
            }
            const comment = targetSdk.collab.resolveComment(commentId, resolvedBy);
            return {comment};
        }
        if (name === "collab_audit_log") {
            const targetUnitId = typeof args.unitId === "string" && args.unitId ? args.unitId : undefined;
            if (typeof args.rollbackEditId === "string" && args.rollbackEditId) {
                const res = targetSdk.collab.rollbackEdit(args.rollbackEditId);
                if (res.ok && !wtId) this.persist();
                return res;
            }
            return {
                audit: targetSdk.collab.listAudit({
                    unitId: targetUnitId,
                    actor: typeof args.actor === "string" ? args.actor : undefined,
                }),
            };
        }

        if (name === "automation_list") {
            const limit = typeof args.logLimit === "number" ? args.logLimit : 20;
            return {
                rules: targetSdk.automations.listRules(),
                logs: targetSdk.automations.listLogs(limit),
            };
        }
        if (name === "automation_create") {
            const rule = targetSdk.automations.createRule({
                name: String(args.name ?? "Untitled Automation"),
                trigger: (args.trigger ?? {kind: "manual"}) as never,
                actions: Array.isArray(args.actions) ? (args.actions as never) : [],
                enabled: typeof args.enabled === "boolean" ? args.enabled : true,
            });
            return {rule};
        }
        if (name === "automation_run") {
            const payload = (args.payload && typeof args.payload === "object" ? args.payload : {}) as Record<string, unknown>;
            if (typeof args.ruleId === "string" && args.ruleId) {
                const log = await targetSdk.automations.runRule(args.ruleId, payload);
                if (!wtId) this.persist();
                return {log};
            }
            const triggerKind = (typeof args.triggerKind === "string" ? args.triggerKind : "manual") as never;
            const logs = await targetSdk.automations.emit(triggerKind, payload);
            if (!wtId) this.persist();
            return {logs};
        }

        if (name === "project_list") {
            const validStatuses = new Set<ProjectStatus>(["discovery", "planning", "in_progress", "launched", "archived"]);
            const status =
                typeof args.status === "string" && validStatuses.has(args.status as ProjectStatus)
                    ? (args.status as ProjectStatus)
                    : undefined;
            const projects = targetSdk.listProjects(status);
            return {count: projects.length, projects};
        }
        if (name === "project_create") {
            const projName = String(args.name ?? "").trim();
            if (!projName) throw new Error("name is required");
            const validStatuses = new Set<ProjectStatus>(["discovery", "planning", "in_progress", "launched", "archived"]);
            const project = targetSdk.createProject({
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
            });
            if (!wtId) this.persist();
            return {project, worktreeId: wtId || undefined};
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
            const specFacade = targetSdk.spec(targetUnitId);
            const spec = specFacade.applyTemplate(templateKind, {
                projectId: typeof args.projectId === "string" ? args.projectId : undefined,
                title,
                owner: typeof args.owner === "string" ? args.owner : undefined,
                targetRelease: typeof args.targetRelease === "string" ? args.targetRelease : undefined,
            });
            if (!wtId) this.persist();
            return {unitId: targetUnitId, worktreeId: wtId || undefined, spec, lint: specFacade.lint()};
        }
        if (name === "spec_agent_bundle") {
            const targetUnitId = typeof args.unitId === "string" ? args.unitId.trim() : "";
            const targetProjectId = typeof args.projectId === "string" ? args.projectId.trim() : "";
            if (targetUnitId) {
                const includeMcpInstructions =
                    typeof args.includeMcpInstructions === "boolean" ? args.includeMcpInstructions : undefined;
                const bundle = targetSdk.spec(targetUnitId).buildAgentPromptBundle({includeMcpInstructions});
                return {
                    kind: "spec",
                    unitId: targetUnitId,
                    worktreeId: wtId || undefined,
                    markdown: bundle.markdown,
                    json: bundle.json,
                };
            }
            if (targetProjectId) {
                const bundle = buildProjectContextBundle(targetSdk.workspace, targetProjectId);
                return {
                    kind: "project",
                    worktreeId: wtId || undefined,
                    ...bundle,
                };
            }
            throw new Error("Either unitId or projectId is required");
        }

        // Allow invoking custom plugin tools registered via office.use() (even without unitId)
        if (targetSdk.listPluginTools().some(pt => pt.name === name)) {
            const out = await targetSdk.invokePluginTool(name, args);
            if (!wtId) this.persist();
            return out;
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
                : undefined;
            const path = targetSdk.slide(unitId).addChart(slideIndex, {
                kind,
                title: typeof args.title === "string" ? args.title : undefined,
                data,
                accentColor: typeof args.accentColor === "string" ? args.accentColor : undefined,
                sourceUnitId: typeof args.sourceUnitId === "string" ? args.sourceUnitId : undefined,
                sourceRange: typeof args.sourceRange === "string" ? args.sourceRange : undefined,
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

        if (name === "form_get") {
            const form = targetSdk.form(unitId);
            return {
                unitId,
                spec: form.getSpec(),
                summary: form.getSummary(),
                responses: form.listResponses(),
            };
        }

        if (name === "form_configure") {
            const form = targetSdk.form(unitId);
            const spec = form.setSpec({
                ...(typeof args.title === "string" ? {title: args.title} : {}),
                ...(typeof args.description === "string" ? {description: args.description} : {}),
                ...(typeof args.targetSheetId === "string" ? {targetSheetId: args.targetSheetId} : {}),
                ...(typeof args.submitLabel === "string" ? {submitLabel: args.submitLabel} : {}),
                ...(Array.isArray(args.fields) ? {fields: args.fields as never} : {}),
            });
            form.ensureTargetSheet();
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, spec};
        }

        if (name === "form_submit_response") {
            const form = targetSdk.form(unitId);
            const answers = (args.answers && typeof args.answers === "object" ? args.answers : {}) as Record<
                string,
                string | number | boolean | null
            >;
            const result = form.submitResponse(answers);
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, ...result};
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

        if (name === "wiki_graph") {
            return targetSdk.wikiGraph();
        }

        if (name === "wiki_create_page") {
            const targetId = String(args.unitId ?? `doc-wiki-${Date.now()}`);
            const title = String(args.title ?? targetId);
            if (!targetSdk.workspace.getUnitMeta(targetId)) {
                targetSdk.workspace.createUnit({id: targetId, kind: "doc", title});
            }
            const parentLine = typeof args.parentTitle === "string" && args.parentTitle.trim() ? `상위: [[${args.parentTitle.trim()}]]` : "";
            const bodyParts = [parentLine, typeof args.body === "string" ? args.body : ""].filter(Boolean).join("\n");
            targetSdk.doc(targetId).appendSection({
                heading: title,
                level: 1,
                body: bodyParts || undefined,
                bullets: Array.isArray(args.bullets) ? args.bullets.map(String) : undefined,
            });
            if (!wtId) this.persist();
            return {unitId: targetId, title, wikiGraph: targetSdk.wikiGraph()};
        }

        if (name === "bases_list_records") {
            return {unitId, ...targetSdk.bases(unitId)};
        }

        if (name === "bases_update_record") {
            const rowIndex = Math.max(1, Math.floor(Number(args.rowIndex ?? 1)));
            const dataset = targetSdk.bases(unitId);
            const sheet = targetSdk.sheet(unitId);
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
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, rowIndex, updatedCols, records: targetSdk.bases(unitId).records};
        }

        if (name === "db_get") {
            const db = targetSdk.db(unitId);
            return {unitId, spec: db.getSpec()};
        }

        if (name === "db_add_column") {
            const col = targetSdk.db(unitId).addColumn({
                id: typeof args.id === "string" ? args.id : undefined,
                name: String(args.name ?? "새 컬럼"),
                type: (typeof args.type === "string" ? args.type : "text") as never,
                options: Array.isArray(args.options) ? args.options.map(String) : undefined,
                width: typeof args.width === "number" ? args.width : undefined,
                required: typeof args.required === "boolean" ? args.required : undefined,
            });
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, column: col};
        }

        if (name === "db_upsert_record") {
            const values = (args.values && typeof args.values === "object" ? args.values : {}) as Record<string, unknown>;
            const record = targetSdk.db(unitId).upsertRecord({
                id: typeof args.id === "string" ? args.id : undefined,
                values,
                updatedBy: typeof args.updatedBy === "string" ? args.updatedBy : undefined,
            });
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, record};
        }

        if (name === "db_query") {
            const records = targetSdk.db(unitId).queryRecords({
                search: typeof args.search === "string" ? args.search : undefined,
                where: Array.isArray(args.where) ? (args.where as never) : undefined,
                sortBy: args.sortBy && typeof args.sortBy === "object" ? (args.sortBy as never) : undefined,
                limit: typeof args.limit === "number" ? args.limit : undefined,
            });
            return {unitId, count: records.length, records};
        }

        if (name === "notebook_get") {
            const nb = targetSdk.notebook(unitId);
            return {unitId, spec: nb.getSpec(), dataSources: nb.listDataSources()};
        }

        if (name === "notebook_add_cell") {
            const cell = targetSdk.notebook(unitId).addCell({
                id: typeof args.id === "string" ? args.id : undefined,
                name: typeof args.name === "string" ? args.name : undefined,
                type: (args.type === "markdown" || args.type === "js" ? args.type : "sql"),
                source: String(args.source ?? ""),
            });
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, cell};
        }

        if (name === "notebook_run") {
            const nb = targetSdk.notebook(unitId);
            const results = typeof args.cellId === "string" && args.cellId ? [nb.runCell(args.cellId)] : nb.runAll();
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, results};
        }

        if (name === "spec_get") {
            const specFacade = targetSdk.spec(unitId);
            const spec = specFacade.getSpec();
            const lint = specFacade.lint();
            const graph = targetSdk.traceabilityGraph();
            const traceability = {
                outgoing: graph.edges.filter(e => e.fromUnitId === unitId),
                backlinks: graph.backlinksByUnitId[unitId] ?? [],
            };
            return {unitId, worktreeId: wtId || undefined, spec, lint, traceability};
        }

        if (name === "spec_upsert_requirement") {
            const specFacade = targetSdk.spec(unitId);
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
            const requirement = specFacade.upsertRequirement({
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
            });
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, requirement, lint: specFacade.lint()};
        }

        if (name === "spec_link_artifact") {
            const targetUnitId = String(args.targetUnitId ?? "").trim();
            if (!targetUnitId) throw new Error("targetUnitId is required");
            const specFacade = targetSdk.spec(unitId);
            const embed = specFacade.addEmbed({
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
            });
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, embed, lint: specFacade.lint()};
        }

        if (name === "spec_lint") {
            const lint = targetSdk.spec(unitId).lint();
            return wtId ? {...lint, worktreeId: wtId} : lint;
        }

        if (name === "spec_signoff") {
            const specFacade = targetSdk.spec(unitId);
            const signoff = specFacade.setSignoff({
                role: (typeof args.role === "string" ? args.role : "PM") as SpecSignoffRole,
                reviewer: typeof args.reviewer === "string" ? args.reviewer : undefined,
                status: (typeof args.status === "string" ? args.status : "pending") as SpecSignoffStatus,
                required: typeof args.required === "boolean" ? args.required : undefined,
                comment: typeof args.comment === "string" ? args.comment : undefined,
            });
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, signoff, lint: specFacade.lint()};
        }

        if (name === "spec_sync_to_database") {
            const specFacade = targetSdk.spec(unitId);
            const dbUnitId = typeof args.dbUnitId === "string" && args.dbUnitId.trim() ? args.dbUnitId.trim() : undefined;
            const result = specFacade.syncToDatabase(dbUnitId);
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, ...result, lint: specFacade.lint()};
        }

        if (name === "spec_generate_deck") {
            const specFacade = targetSdk.spec(unitId);
            const slideUnitId =
                typeof args.slideUnitId === "string" && args.slideUnitId.trim() ? args.slideUnitId.trim() : undefined;
            const result = specFacade.generateDeck(slideUnitId, {replace: Boolean(args.replace)});
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, ...result};
        }

        if (name === "spec_clarify") {
            const specFacade = targetSdk.spec(unitId);
            const answer = typeof args.answer === "string" ? args.answer.trim() : "";
            if (!answer) {
                return {
                    unitId,
                    worktreeId: wtId || undefined,
                    readinessScore: specFacade.lint().readinessScore,
                    questions: specFacade.getClarificationQuestions(),
                };
            }
            const result = specFacade.answerClarification({
                questionId: typeof args.questionId === "string" ? args.questionId : "",
                answer,
                targetId: typeof args.targetId === "string" ? args.targetId : undefined,
                term: typeof args.term === "string" ? args.term : undefined,
            });
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, ...result};
        }

        if (name === "spec_generate_flow_board") {
            const specFacade = targetSdk.spec(unitId);
            const result = specFacade.generateFlowBoard({
                boardUnitId:
                    typeof args.boardUnitId === "string" && args.boardUnitId.trim() ? args.boardUnitId.trim() : undefined,
                title: typeof args.title === "string" && args.title.trim() ? args.title.trim() : undefined,
                embedInSectionId:
                    typeof args.embedInSectionId === "string" && args.embedInSectionId.trim()
                        ? args.embedInSectionId.trim()
                        : undefined,
            });
            if (!wtId) this.persist();
            return {
                unitId,
                worktreeId: wtId || undefined,
                boardUnitId: result.boardUnitId,
                nodeCount: result.nodeCount,
                edgeCount: result.edgeCount,
                embedId: result.embedId,
                svgLength: result.svg.length,
            };
        }

        if (name === "workflow_get") {
            const wf = targetSdk.workflow(unitId);
            return {
                unitId,
                worktreeId: wtId || undefined,
                spec: wf.getSpec(),
                topology: wf.topologicalOrder(),
                lint: wf.lint(),
                yaml: wf.exportPipelineYaml(),
            };
        }
        if (name === "workflow_add_node") {
            const wf = targetSdk.workflow(unitId);
            const node = wf.addNode({
                id: typeof args.id === "string" ? args.id : undefined,
                type: (typeof args.type === "string" ? args.type : "action") as never,
                label: String(args.label ?? "Step"),
                x: typeof args.x === "number" ? args.x : undefined,
                y: typeof args.y === "number" ? args.y : undefined,
                config: args.config && typeof args.config === "object" && !Array.isArray(args.config) ? (args.config as Record<string, unknown>) : undefined,
                secretRef: typeof args.secretRef === "string" ? args.secretRef : undefined,
            });
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, node, lint: wf.lint()};
        }
        if (name === "workflow_connect") {
            const wf = targetSdk.workflow(unitId);
            const edge = wf.connect({
                id: typeof args.id === "string" ? args.id : undefined,
                fromNodeId: String(args.fromNodeId ?? ""),
                toNodeId: String(args.toNodeId ?? ""),
                fromPort: typeof args.fromPort === "string" ? args.fromPort : undefined,
                toPort: typeof args.toPort === "string" ? args.toPort : undefined,
                conditionLabel: typeof args.conditionLabel === "string" ? args.conditionLabel : undefined,
            });
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, edge, topology: wf.topologicalOrder(), lint: wf.lint()};
        }
        if (name === "flags_get") {
            const fl = targetSdk.flags(unitId);
            return {unitId, worktreeId: wtId || undefined, spec: fl.getSpec(), lint: fl.lint()};
        }
        if (name === "flags_upsert") {
            const fl = targetSdk.flags(unitId);
            const flag = fl.upsertFlag({
                id: typeof args.id === "string" ? args.id : undefined,
                key: String(args.key ?? ""),
                description: typeof args.description === "string" ? args.description : undefined,
                enabled: typeof args.enabled === "boolean" ? args.enabled : undefined,
                rolloutPct: typeof args.rolloutPct === "number" ? args.rolloutPct : undefined,
                targeting: Array.isArray(args.targeting) ? (args.targeting as never) : undefined,
                envOverrides: args.envOverrides && typeof args.envOverrides === "object" ? (args.envOverrides as never) : undefined,
                owner: typeof args.owner === "string" ? args.owner : undefined,
            });
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, flag, lint: fl.lint()};
        }
        if (name === "flags_evaluate") {
            const fl = targetSdk.flags(unitId);
            const result = fl.evaluate(String(args.key ?? ""), {
                env: typeof args.env === "string" ? args.env : undefined,
                userId: typeof args.userId === "string" ? args.userId : undefined,
                attributes: args.attributes && typeof args.attributes === "object" ? (args.attributes as Record<string, string | number | boolean>) : undefined,
            });
            return {unitId, worktreeId: wtId || undefined, ...result};
        }
        if (name === "api_get") {
            const api = targetSdk.api(unitId);
            return {
                unitId,
                worktreeId: wtId || undefined,
                spec: api.getSpec(),
                lint: api.lint(),
                openapi: api.exportOpenApi(),
            };
        }
        if (name === "api_upsert_endpoint") {
            const api = targetSdk.api(unitId);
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
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, endpoint, lint: api.lint()};
        }
        if (name === "api_upsert_schema") {
            const api = targetSdk.api(unitId);
            const schema = api.upsertSchema({
                id: typeof args.id === "string" ? args.id : undefined,
                name: String(args.name ?? "Model"),
                fields: Array.isArray(args.fields) ? (args.fields as never) : [],
            });
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, schema, lint: api.lint()};
        }

        if (name === "timeline_get") {
            const tl = targetSdk.timeline(unitId);
            return {unitId, worktreeId: wtId || undefined, spec: tl.getSpec(), srt: tl.exportSrt(), lint: tl.lint()};
        }
        if (name === "timeline_add_clip") {
            const tl = targetSdk.timeline(unitId);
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
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, clip, lint: tl.lint()};
        }
        if (name === "timeline_add_marker") {
            const tl = targetSdk.timeline(unitId);
            const marker = tl.addMarker({
                id: typeof args.id === "string" ? args.id : undefined,
                timeMs: Number(args.timeMs ?? 0),
                label: String(args.label ?? "Marker"),
                note: typeof args.note === "string" ? args.note : undefined,
                color: typeof args.color === "string" ? args.color : undefined,
            });
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, marker, lint: tl.lint()};
        }
        if (name === "diagram_get") {
            const diag = targetSdk.diagram(unitId);
            return {unitId, worktreeId: wtId || undefined, spec: diag.getSpec(), mermaid: diag.exportMermaid(), lint: diag.lint()};
        }
        if (name === "diagram_add_node") {
            const diag = targetSdk.diagram(unitId);
            const node = diag.addNode({
                id: typeof args.id === "string" ? args.id : undefined,
                label: String(args.label ?? "Node"),
                shape: typeof args.shape === "string" ? (args.shape as never) : undefined,
                group: typeof args.group === "string" ? args.group : undefined,
                x: typeof args.x === "number" ? args.x : undefined,
                y: typeof args.y === "number" ? args.y : undefined,
            });
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, node, mermaid: diag.exportMermaid(), lint: diag.lint()};
        }
        if (name === "diagram_connect") {
            const diag = targetSdk.diagram(unitId);
            const edge = diag.connect({
                id: typeof args.id === "string" ? args.id : undefined,
                fromNodeId: String(args.fromNodeId ?? ""),
                toNodeId: String(args.toNodeId ?? ""),
                label: typeof args.label === "string" ? args.label : undefined,
                style: typeof args.style === "string" ? (args.style as never) : undefined,
            });
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, edge, mermaid: diag.exportMermaid(), lint: diag.lint()};
        }
        if (name === "dashboard_get") {
            const dash = targetSdk.dashboard(unitId);
            return {unitId, worktreeId: wtId || undefined, header: dash.getSpec().header, widgets: dash.resolveWidgets(), lint: dash.lint()};
        }
        if (name === "dashboard_upsert_widget") {
            const dash = targetSdk.dashboard(unitId);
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
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, widget, widgets: dash.resolveWidgets(), lint: dash.lint()};
        }
        if (name === "dashboard_remove_widget") {
            const dash = targetSdk.dashboard(unitId);
            const removed = dash.removeWidget(String(args.widgetId ?? ""));
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, removed, lint: dash.lint()};
        }
        if (name === "design_get") {
            const des = targetSdk.design(unitId);
            return {unitId, worktreeId: wtId || undefined, spec: des.getSpec(), cssTokens: des.exportCssTokens(), svg: des.exportSvg(), lint: des.lint()};
        }
        if (name === "design_add_frame") {
            const des = targetSdk.design(unitId);
            const frame = des.addFrame({
                id: typeof args.id === "string" ? args.id : undefined,
                name: String(args.name ?? "Frame"),
                x: typeof args.x === "number" ? args.x : undefined,
                y: typeof args.y === "number" ? args.y : undefined,
                width: typeof args.width === "number" ? args.width : undefined,
                height: typeof args.height === "number" ? args.height : undefined,
                background: typeof args.background === "string" ? args.background : undefined,
            });
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, frame, lint: des.lint()};
        }
        if (name === "design_add_layer") {
            const des = targetSdk.design(unitId);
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
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, layer, lint: des.lint()};
        }
        if (name === "issue_get") {
            const iss = targetSdk.issue(unitId);
            return {unitId, worktreeId: wtId || undefined, spec: iss.getSpec(), markdown: iss.exportMarkdown(), lint: iss.lint()};
        }
        if (name === "issue_upsert") {
            const iss = targetSdk.issue(unitId);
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
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, issue, lint: iss.lint()};
        }
        if (name === "issue_move_status") {
            const iss = targetSdk.issue(unitId);
            const issue = iss.moveStatus(String(args.issueId ?? ""), (typeof args.status === "string" ? args.status : "todo") as never);
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, issue, lint: iss.lint()};
        }
        if (name === "schedule_get") {
            const sch = targetSdk.schedule(unitId);
            return {unitId, worktreeId: wtId || undefined, spec: sch.getSpec(), ics: sch.exportIcs(), lint: sch.lint()};
        }
        if (name === "schedule_upsert_item") {
            const sch = targetSdk.schedule(unitId);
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
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, item, lint: sch.lint()};
        }
        if (name === "schedule_remove_item") {
            const sch = targetSdk.schedule(unitId);
            const removed = sch.removeItem(String(args.itemId ?? ""));
            if (!wtId) this.persist();
            return {unitId, worktreeId: wtId || undefined, removed, lint: sch.lint()};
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
