---
name: barocss-office
description: Operate BaroCSS Office (Docs/Wiki, Sheets/Bases, Slides, Boards, Forms) via Headless Node.js SDK, Multi-Agent Collab (`office.collab`), Plugin API (`office.use`), CLI (`office setup --client claude|codex`), and Progressive Disclosure MCP (5 core tools in compact mode covering 43+ capabilities).
---

# BaroCSS Office — AI Agent Skill

Use this skill whenever creating, editing, auditing, or syncing **Docs**, **Sheets**, **Slides**, **Boards**, and **Forms** powered by `@barocss/office-sdk` and `@barocss/doc-sync` CRDT.

## 1. Quick Connect (Compact 5-Tool MCP Server)

By default (`--toolset compact`), the MCP server exposes only **5 core tools** (`office_discover_tools`, `office_invoke`, `office_batch`, `workspace_list`, `office_context_pack`) to save ~85–90% of context tokens while keeping all **43+ tools + plugins** callable on demand:

```json
{
  "mcpServers": {
    "barocss-office": {
      "command": "npx",
      "args": ["-y", "@barocss/office-sdk", "mcp", "--file", "./workspace.json", "--toolset", "compact"]
    }
  }
}
```

Use `--toolset full` for all schemas upfront, or `--toolset sheets,collab` for role-scoped multi-agent workers.

## 2. Progressive Disclosure & Safe AI Editing Loop

1. **Inspect Context**: Call `workspace_list` or `office_context_pack` to inspect all Docs, Sheets, Slides, Boards, Forms, and live `{{sheetId!CellRef}}` bindings.
2. **Discover Needed Tools**: Call `office_discover_tools({ query: "lease" })` or `office_discover_tools({ category: "sheets" })` to fetch exact tool names & schemas on demand.
3. **Coordinate Multi-Agent Leases (when sharing a document)**:
   - Call `office_invoke({ tool: "collab_claim_lease", arguments: { unitId, actor, scope: "range:B2:B5", intent } })` before editing, and leave `@agent` handoffs via `collab_add_comment`.
4. **Branch & Edit via `office_invoke` or `office_batch`**:
   - Branch safely with `worktree_create`, then batch multiple semantic edits in 1 round-trip via `office_batch`:
     - Docs/Wiki: `doc_append_section`, `doc_replace_text`, `wiki_graph`, `wiki_create_page`
     - Sheets/Bases: `sheet_set_range`, `sheet_set_validation`, `office_pivot`, `bases_list_records`, `bases_update_record`
     - Slides/Boards/Forms: `slide_add_kpi_slide`, `slide_add_table`, `slide_add_chart`, `board_add_mindmap_node`, `board_auto_layout`, `form_configure`, `form_submit_response`
5. **Sync & Verify Before Merge**: Run `office_sync_bindings`, `office_lint` (catches `#REF!`, `#DIV/0!`, `SHEET_VALIDATION_VIOLATION`, slide overlaps), and `office_render_preview` (`showLintOverlay: true`), then commit with `worktree_merge` (3-way cell-level auto-merge + conflict protection).

## 3. Key CLI Commands

- `npx @barocss/office-sdk setup --client claude|codex|cursor --write` (defaults to `--toolset compact`)
- `npx @barocss/office-sdk setup --client claude --toolset sheets,collab --write` (domain-scoped agent)
- `npx @barocss/office-sdk skill install --target claude|codex|cursor|antigravity`
