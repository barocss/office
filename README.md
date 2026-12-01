# BaroCSS Office (`barocss/office`)

**Open-Source Collaborative Office Suite & Multi-Agent AI Harness** — edit **Docs & Wiki**, **Sheets & Bases**, **Slides**, **Boards**, and **Forms** in the browser or directly from **Claude Code, OpenAI Codex, and Cursor** over standard MCP (`v1.3.1`).

- **Live Demo & Docs:** [https://barocss.github.io/office/](https://barocss.github.io/office/)
- **Interactive SDK Playground:** [https://barocss.github.io/office/playground](https://barocss.github.io/office/playground)
- **Templates Showcase:** [https://barocss.github.io/office/showcase](https://barocss.github.io/office/showcase)
- **Multi-Agent Co-Editing Guide:** [https://barocss.github.io/office/docs/ai/multi-agent](https://barocss.github.io/office/docs/ai/multi-agent)
- **License:** MIT

---

## Connect Claude Code, OpenAI Codex, or Cursor in 1 Command

Every workspace file runs locally or over real-time CRDT + SSE sync — no cloud lock-in, no API keys required.

```bash
# Claude Code (.mcp.json)
npx @barocss/office-sdk setup --client claude --write

# OpenAI Codex CLI (.codex/config.toml)
npx @barocss/office-sdk setup --client codex --write

# Cursor (.cursor/mcp.json)
npx @barocss/office-sdk setup --client cursor --write

# Or run the standalone stdio MCP server directly
npx @barocss/office-sdk mcp --file ./workspace.json
```

**Built-in MCP Surface (Progressive Disclosure — 5 Tools by Default):**
- **Compact 5-Tool Default (`--toolset compact`, ~88% fewer prompt tokens):** Exposes only `office_discover_tools`, `office_invoke`, `office_batch`, `workspace_list`, and `office_context_pack` in `tools/list`, letting agents search & invoke all **43+ built-in capabilities + `office.use()` plugin tools** on demand. Also supports `--toolset full` or role-scoped `--toolset sheets,collab`.
- **43+ Discoverable Capabilities:** Docs, Wiki Graph (`wiki_graph`, `wiki_create_page`), Sheets & Bases (`bases_list_records`, `bases_update_record`, 64 formulas, Pivot), Slides (tables, charts, themes, auto-fix layout), Boards (sticky notes, mindmap branching, auto-layout), Forms (`form_get`, `form_configure`, `form_submit_response`), **Multi-Agent Collab (`collab_claim_lease`, `collab_release_lease`, `collab_list_leases`, `collab_add_comment`, `collab_list_comments`, `collab_resolve_comment`, `collab_audit_log`)**, Worktree isolation (`worktree_create` / `worktree_merge`), Live Bindings, Linter, and headless SVG Visual Preview.
- **MCP Resources (`@mention` in chat):** `office://workspace/context`, `office://wiki/graph`, `office://bases/<sheetId>`, `office://unit/<unitId>`
- **5 Built-in Slash Prompts:** `office-weekly-report`, `office-audit-sheet`, `office-sprint-plan`, `office-wiki-organize`, `office-mindmap-roadmap`
- **Portable Agent Skill (`SKILL.md`):** `npx @barocss/office-sdk skill install --target claude|codex|cursor|antigravity`

---

## Five Integrated Apps, One Real-Time Workspace

| App | Key Capabilities | File Formats |
| --- | --- | --- |
| **Docs & Wiki** | A4 paginated & continuous web modes, Markdown instant input rules (`# `, `[] `, `> `, `` ``` ``), `/` slash menu, real-time `[[` wikilink autocomplete, clickable inline wiki chips, page tree & live backlinks, Track Changes, tables & comments | **DOCX** (Import & Export), Markdown, HTML, Print PDF |
| **Sheets & Bases** | 1,000×52 virtual-scrolled Canvas 2D grid with live agent lease overlays, 64 spreadsheet functions (`XLOOKUP`, `SUMIFS`, `INDEX/MATCH`, `SPARKLINE`, `PMT`, etc.), Borders, Wrap Text, decimal controls, per-column checkbox filters (`▼`), Find & Replace (`⌘H`), right-click menu, Pivot tables, live charts, and **Bases 3-way view (`Grid \| Kanban \| Timeline Gantt` + Record Detail Drawer)** | **XLSX** (Import & Export), CSV, JSON |
| **Slides** | 16:9 canvas with smart guides, tables, live SVG charts, 1-click 4 design themes, split-screen **Presenter Console** (live next slide, elapsed timer, adjustable speaker notes), and Docs-to-Deck synthesis | **PPTX** (Import & Export), 2× PNG, Print PDF, SVG |
| **Boards** | Infinite dot-grid whiteboard & mindmap, marquee multi-select, **Section Frames** (group-drag), freehand pen drawing, shapes & text labels, interactive connector labels/styles, tidy tree Auto-Layout, minimap, and real-time collaborator cursors | **SVG**, 2× **PNG**, JSON |
| **Forms** | Structured intake form builder (7 field types + required validation), live submission view, automatic row append into a linked `SheetUnit`, real-time response analytics, and automatic Docs/Slides binding refresh | Linked `SheetUnit` rows + Live Bindings |

- **Multi-Agent Collaborative Editing (`office.collab` + `/api/collab/*` SSE):** Multiple AI agents edit one document or sheet concurrently without semantic trampling using TTL **2D Region Leases** (`range:B2:B5`, `block:1-3`), **`@agent` Handoff Comment Threads**, **Per-Agent Selective Rollback (`rollbackEdit`)**, **Cell-Level 3-Way Sheet Worktree Auto-Merge**, and live colored lease frames rendered right on the Sheets Canvas.
- **Cross-Unit Live Data Bindings:** Reference live sheet cells inside Docs and Slides with `{{sheet-q4-rev!B5:currency}}` — when numbers change in Sheets or new Form responses arrive, reports and slides update in 1 click without manual copy-paste.
- **Workspace File Manager (`⌘O`) + Dual-Look UI (`AI Space` & `Classic Office`) + `KO / EN` Language Toggle:** Create, rename, duplicate, and switch between any unit across all 5 apps instantly, with `⌘K` context-aware AI quick actions and 1-click 3-Agent Co-Editing demo.

---

## TypeScript SDK Quickstart

```bash
npm install @barocss/office-sdk @barocss/office-core
```

```ts
import { Workspace } from "@barocss/office-core";
import { createOffice, createOfficeWorktree } from "@barocss/office-sdk";

const ws = new Workspace({ actor: "app" });
ws.createUnit({ id: "sheet-rev", kind: "sheet", title: "Q4 Revenue" });
ws.createUnit({ id: "doc-report", kind: "doc", title: "Q4 Executive Report" });

const office = createOffice(ws);
office.sheet("sheet-rev").setTable("A1", ["Product", "Revenue"], [
  ["Docs", 48_000_000],
  ["Sheets", 35_000_000],
  ["Total", "=SUM(B2:B3)"],
]);

// Multi-Agent Region Lease + @agent Handoff + Per-Agent Selective Rollback
const { record } = office.collab.runAsAgent(
  { unitId: "sheet-rev", actor: "finance-agent", scope: "range:B2:B4", intent: "Apply Q4 actuals" },
  () => office.sheet("sheet-rev").setCell("B2", 56_000_000),
);
office.collab.addComment({
  unitId: "doc-report",
  target: "section:1",
  author: "finance-agent",
  body: "@writer-agent Updated B2 actuals. Please refresh summary bindings.",
});

// Safe isolated draft (Git worktree style with cell-level 3-way merge)
const draft = createOfficeWorktree(ws, { title: "Update Q4 summary", author: "writer-agent" });
draft.sdk.doc("doc-report").appendSection({
  heading: "Q4 Highlights",
  body: "Total revenue reached {{sheet-rev!B4:currency}}.",
});
draft.sdk.syncBindings();

const report = draft.diff();
if (report.lint.ok) draft.merge();

// Roll back ONLY finance-agent without undoing writer-agent's edits
// office.collab.rollbackEdit(record.id);
```

---

## Published npm Packages (`v1.3.1`)

| Package | Role |
| --- | --- |
| [`@barocss/office-sdk`](https://www.npmjs.com/package/@barocss/office-sdk) | Unified OfficeSDK (5 Apps), Multi-Agent Collab (`office.collab`), Wiki Graph, Bases, Forms, Worktrees, Plugins (`office.use`), Headless SVG Preview, 43-Tool MCP Server & CLI |
| [`@barocss/office-core`](https://www.npmjs.com/package/@barocss/office-core) | Isomorphic `Workspace`, `DocUnit`, `SheetUnit`, LocalStorage & HTTP/SSE CRDT transports |
| [`@barocss/office-schemas`](https://www.npmjs.com/package/@barocss/office-schemas) | Versioned CRDT schemas for Docs, Sheets, Slides, Boards, Forms, and Workspace metadata |
| [`@barocss/office-doc`](https://www.npmjs.com/package/@barocss/office-doc) | Native Docs editor, Markdown input rules, A4 pagination, Track Changes, DOCX/MD/HTML I/O |
| [`@barocss/office-sheet`](https://www.npmjs.com/package/@barocss/office-sheet) | 64-function formula engine, formatting, validation, Pivot, Bases extractor, XLSX/CSV I/O |
| [`@barocss/office-slide`](https://www.npmjs.com/package/@barocss/office-slide) | Slides & Boards CRDT models, templates, alignment guides, PPTX bidirectional I/O |
| [`@barocss/office-ai-harness`](https://www.npmjs.com/package/@barocss/office-ai-harness) | AI proposal review queue, bounded context slicing, and LLM tool loop |

---

## Local Development & Self-Hosting

### Run locally (Node.js >= 22.18)

```bash
npm install
npm run build
npm test

# Start the web app (http://localhost:5175)
npm run dev:web

# Optional: start the live HTTP/SSE sync + Presence + Multi-Agent Collab + MCP server (http://127.0.0.1:5420)
npm run dev:server
```

### Self-Host with Docker (1 Command)

Serves the full Web Office UI, real-time CRDT sync (`/api/docs`, `/api/sheets`), cross-device Presence (`/api/presence`), durable Multi-Agent Leases/Comments (`/api/collab/*` + SSE `/api/collab/stream`), and HTTP MCP (`/api/mcp`) from a single container with durable JSONL storage:

```bash
docker compose up -d
# Open http://localhost:5420
```

---

## License

MIT © [BaroCSS](https://github.com/barocss/office)
