---
name: barocss-office
description: Operate BaroCSS Office v1.8.0 (8 native CRDT apps — Docs, Sheets, Slides, Boards, Forms, Databases, Notebooks, Spec Studio Pro) via Headless Node.js SDK, Multi-Agent Collab (`office.collab`), Plugin API (`office.use`), CLI (`office setup --client claude|codex`), and Progressive Disclosure MCP (5-Tool Compact Mode `BAROCSS_MCP_COMPACT=1` covering 65+ tools + Spec-Driven Development closed loop).
---

# BaroCSS Office v1.8.0 — AI Agent Skill (8 Apps + Spec Studio Pro)

Use this skill whenever creating, editing, auditing, syncing, or executing Spec-Driven Development (SDD) across **BaroCSS Office v1.8.0**'s **8 native CRDT apps** powered by `@barocss/office-sdk` and `@barocss/doc-sync`.

## 1. The 8 Native CRDT Apps

| # | App | Unit Kind | Core Capabilities |
|---|-----|-----------|-------------------|
| 1 | **Docs** | `doc` | Rich prose & Wiki (`[[wikilinks]]`), live `{{unitId!A1}}` bindings, 2-column layout, focus mode, block drag handle |
| 2 | **Sheets** | `sheet` | 68 formulas, freeze panes, conditional formatting, multi-sheet tabs, data validation (`SHEET_VALIDATION_VIOLATION`), format painter |
| 3 | **Slides** | `slide` | Presets, layers, master footer, thumbnail DnD, `Spec→Deck` synthesis |
| 4 | **Boards** | `board` | Infinite SVG canvas, Mermaid import, Presentation Tour, Timer, Dot Voting, Auto-Cluster, `Flow→Board` synthesis |
| 5 | **Forms** | `form` | Multi-page wizard, 4 templates, field DnD, URL pre-fill, live `Form→Database` routing |
| 6 | **Databases** | `database` | Table, Kanban, Calendar, Timeline, Gallery views, Relations & Rollups, Group-By, CSV import, `REQ↔DB` sync |
| 7 | **Notebooks** | `notebook` | Executable SQL (`INNER`/`LEFT JOIN`) + sandboxed JS cells, Reactive Params & DAG, Chart/Pie outputs, `?mode=app` |
| 8 | **Spec Studio** | `spec` | Project Hub with Constitution & Non-Goals, 5 Templates (`PRD`, `UX Spec`, `RFC`, `Proposal`, `GTM`), 0–100% Readiness & Ambiguity Linter, Clarification Queue, `Given/When/Then` Acceptance Criteria, Live 6-App Embeds & Bidirectional Backlinks, `REQ↔DB` Sync, `Spec→Deck`, `Flow→Board`, `?mode=review` Sign-off, and AI Agent SDD Prompt Bundle |

## 2. Quick Connect: 5-Tool Compact Mode vs Full Mode

- **5-Tool Compact Mode (Default — `BAROCSS_MCP_COMPACT=1` / `--toolset compact`)**: Exposes only **5 core tools** (`office_discover_tools`, `office_invoke`, `office_batch`, `workspace_list`, `office_context_pack`), cutting initial schema tokens by ~85–90% while keeping all **65+ tools + plugins** discoverable and callable on demand.
- **Full Mode (`BAROCSS_MCP_COMPACT=0` / `--toolset full`)**: Exposes all **65+ tools** upfront.
- **Domain-Scoped Mode**: Pass `--toolset spec,database,worktree` or `--toolset sheets,collab` for role-scoped multi-agent workers.

```json
{
  "mcpServers": {
    "barocss-office": {
      "command": "npx",
      "args": ["-y", "@barocss/office-sdk", "mcp", "--file", "./workspace.json", "--toolset", "compact"],
      "env": {
        "BAROCSS_MCP_COMPACT": "1"
      }
    }
  }
}
```

### MCP Resources

Read live CRDT snapshots and SDD bundles directly via MCP `resources/read`:

- `office://project/<projectId>/bundle` — Project Constitution, Non-Goals, primary Spec, requirements, linked units, and SDD context bundle
- `office://spec/<unitId>` — Normalized Spec JSON, readiness score, ambiguity diagnostics, and traceability metadata (`office://spec/<unitId>/markdown` for Markdown)
- `office://workspace/context` — Compact cross-app Workspace Context Pack & live `{{unitId!A1}}` bindings
- `office://unit/<unitId>`, `office://wiki/graph`, `office://bases/<unitId>` — Direct unit, Wiki graph, and Bases tracker views

## 3. Spec Studio & Project Tool Reference (`spec_*` & `project_*`)

Discover exact schemas on demand with `office_discover_tools({ category: "spec" })` and call via `office_invoke` / `office_batch`:

- **Project Hub**: `project_create`, `project_list`
- **Spec Authoring & Reading**: `spec_create_from_template` (`PRD`, `UX Spec`, `RFC`, `Proposal`, `GTM`), `spec_read`, `spec_agent_bundle`, `spec_traceability_graph`
- **Readiness & Ambiguity Gate**: `spec_lint` (0–100% Readiness & Ambiguity Linter), `spec_clarify` (Clarification Queue resolution)
- **Requirements & Execution Sync**: `spec_req_upsert` (`REQ-xxx` + `Given/When/Then` Acceptance Criteria), `spec_req_sync_db` (bidirectional `REQ↔DB` sync)
- **Live 6-App Embeds & Governance**: `spec_embed_add`, `spec_embed_refresh`, `spec_decision_add`, `spec_signoff_update` (`?mode=review` sign-offs)
- **Cross-App Synthesis**: `spec_generate_deck` (`Spec→Deck` Slides), `spec_generate_flow_board` (`Flow→Board` interactive Boards)

### Companion App & Collab Tools

- **Docs / Wiki**: `doc_read`, `doc_append_section`, `doc_replace_text`, `wiki_graph`, `wiki_create_page`
- **Sheets / Bases**: `sheet_read_range`, `sheet_set_range`, `sheet_set_validation`, `office_pivot`, `bases_list_records`, `bases_update_record`
- **Slides / Boards / Forms**: `slide_add_kpi_slide`, `slide_add_table`, `slide_add_chart`, `slide_autofix`, `board_add_sticky`, `board_add_mindmap_node`, `board_connect`, `board_auto_layout`, `form_get`, `form_configure`, `form_submit_response`
- **Databases / Notebooks / Automations**: `db_get`, `db_add_column`, `db_upsert_record`, `db_query`, `notebook_get`, `notebook_add_cell`, `notebook_run`, `automation_list`, `automation_create`, `automation_run`
- **Collab & Worktrees**: `collab_claim_lease`, `collab_release_lease`, `collab_list_leases`, `collab_add_comment`, `collab_resolve_comment`, `collab_audit_log`, `worktree_create`, `worktree_propose`, `worktree_merge`, `worktree_discard`

## 4. SDD Closed-Loop Recipe for Coding Agents

Follow this 5-step Spec-Driven Development loop whenever implementing a feature backed by BaroCSS Office:

1. **Read Project Constitution & Spec**: Read `office://project/<projectId>/bundle` (or invoke `spec_agent_bundle` / `spec_read`) to load Project Constitution, Non-Goals, active `REQ-xxx` specs, and linked artifacts before touching code.
2. **Eliminate Ambiguity Before Coding**: Run `spec_lint` and resolve every flagged ambiguity or open item via `spec_clarify` until readiness is green and `Given/When/Then` Acceptance Criteria are concrete.
3. **Synthesize UX Flow & Sync Execution Tasks**: Generate or update the visual user flow on Boards with `spec_generate_flow_board`, and sync requirements to the project Database with `spec_req_sync_db` (`REQ↔DB`).
4. **Implement in an Isolated CRDT Worktree**: Branch workspace changes with `worktree_create` (claiming region leases via `collab_claim_lease` when collaborating with other agents), batch edits with `office_batch`, run `office_sync_bindings` + `office_lint` (catches `#REF!`, `#DIV/0!`, `SHEET_VALIDATION_VIOLATION`, and slide overlaps) + `office_render_preview` (`showLintOverlay: true`), then submit with `worktree_propose` (or `worktree_merge` for 3-way auto-merge).
5. **Verify Acceptance Criteria & Close the Loop**: Validate every `REQ-xxx` `Given/When/Then` criterion against tests/evidence, update requirement status to `verified` via `spec_req_upsert`, and re-sync (`spec_req_sync_db` / `spec_embed_refresh`).

## 5. Key CLI Commands

- `npx @barocss/office-sdk setup --client claude|codex|cursor --write` (defaults to 5-tool compact mode)
- `npx @barocss/office-sdk setup --client claude --toolset spec,database,worktree --write` (SDD-scoped agent)
- `npx @barocss/office-sdk setup --client claude --toolset full --write` (all 65+ tools upfront)
- `npx @barocss/office-sdk skill install --target claude|codex|cursor|antigravity`
- `npx @barocss/office-sdk skill show`
