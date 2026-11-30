---
name: barocss-office
description: Operate BaroCSS Office (Docs, Sheets, Slides, Boards) via Headless Node.js SDK, Plugin API (office.use), CLI, and 28 MCP tools with CRDT Worktree PR review, cross-unit live bindings, 64 Excel formulas, Data Validation, Named Ranges, and SVG visual verification.
---

# BaroCSS Office — AI Agent Skill

Use this skill whenever creating, editing, auditing, or syncing **Docs**, **Sheets**, **Slides**, and **Boards** powered by `@barocss/office-sdk` and `@barocss/doc-sync` CRDT.

## 1. Quick Connect (MCP Server)

Connect via stdio (works standalone on a JSON file or proxied to a live HTTP/SSE server):

```json
{
  "mcpServers": {
    "barocss-office": {
      "command": "npx",
      "args": ["-y", "@barocss/office-sdk", "mcp-stdio", "--file", "./workspace.json"]
    }
  }
}
```

## 2. Recommended Safe AI Editing Loop (Git-like Worktree)

1. **Inspect Context**: Call `office_context_pack` or `office_search` to discover all Docs, Sheets, Slides, and existing `{{sheetId!CellRef}}` bindings.
2. **Branch Safely**: Call `worktree_create` to clone all units into an isolated CRDT worktree.
3. **Apply Semantic Edits**:
   - Docs: `doc_append_section`
   - Sheets: `sheet_set_range`, `sheet_set_validation` (supports 64 Excel formulas including `XLOOKUP`, `IFS`, `SUMPRODUCT`, `COUNTIFS`, `SPARKLINE`, cross-sheet refs `'Sheet'!B2:B4`, pivot via `office_pivot`)
   - Slides: `slide_add_kpi_slide`, `slide_add_table`, `slide_add_chart`, `slide_generate_from_doc`
   - Boards: `board_add_sticky`, `board_add_mindmap_node`, `board_connect`
   - Plugins & Batch: `office_list_plugins`, `office_batch` (up to 20 tool calls in 1 round-trip)
4. **Sync Cross-Unit Live Bindings**: Call `office_sync_bindings` with `worktreeId` so Docs & Slides stay in sync with evaluated Sheet formulas.
5. **Verify Before Merge**: Call `office_lint` (catches `#REF!`, `#DIV/0!`, `SHEET_VALIDATION_VIOLATION`, slide overlaps) and `office_render_preview` (`showLintOverlay: true`).
6. **Merge**: Call `worktree_merge` (automatically runs 3-way conflict detection against concurrent human edits).

## 3. Headless Node.js SDK (Fluent Facade API)

```ts
import { Workspace } from "@barocss/office-core";
import { createOffice, createOfficeWorktree } from "@barocss/office-sdk";

const ws = new Workspace({ actor: "ai_agent" });
const office = createOffice(ws);

const sheet = office.sheet("sheet-q4-rev");
sheet.defineNamedRange("Q4_REV", "B2:B4");
sheet
  .range("D2:D4")
  .setValidation({ type: "list", options: ["초과 달성", "진행 중", "미달"] });
sheet.setCell("B5", "=SUM(Q4_REV)");

const wt = createOfficeWorktree(ws, { title: "Q4 update" });
wt.sdk.syncBindings();
const lint = wt.sdk.lintAll();
if (lint.ok) wt.merge();
```

## 4. Key CLI Commands

- `npx @barocss/office-sdk init ./workspace.json`
- `npx @barocss/office-sdk context-pack --server http://127.0.0.1:5420`
- `npx @barocss/office-sdk lint --server http://127.0.0.1:5420`
- `npx @barocss/office-sdk preview slide-exec --lint-overlay --out preview.svg`
- `npx @barocss/office-sdk skill install --target claude`
