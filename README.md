# BaroCSS Office (`barocss/office`)

**Open-Source Collaborative Office Suite & Multi-Agent AI Harness (`v2.2.0`)** — edit **8 Core Office Apps** (**Docs & Wiki**, **Sheets & Bases**, **Slides**, **Boards**, **Forms**, **Relational Database**, **Executable SQL/JS Notebook**, **Spec Studio Pro**) plus **9 Non-Document Collaborative CRDT Apps** (**Workflow DAG**, **Feature Flags**, **OpenAPI 3.1**, **Timeline**, **Diagram**, **Live Dashboard**, **Design Canvas**, **Issue Tracker**, **Schedule**) across **1-Command Docker Self-Hosting (`Personal · Team · Company` 3-Tier Workspaces)** or directly from **Claude Code, OpenAI Codex, and Cursor** over standard MCP.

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
- **Compact 5-Tool Default (`--toolset compact`, ~90% fewer prompt tokens):** Exposes only `office_discover_tools`, `office_invoke`, `office_batch`, `workspace_list`, and `office_context_pack` in `tools/list`, letting agents search & invoke all **70+ built-in capabilities + `office.use()` plugin tools** on demand (with EN/KO discovery). Also supports `--toolset full` or role-scoped `--toolset sheets,collab`.
- **70+ Discoverable Capabilities:** Docs, Wiki Graph, Sheets & Bases (68 formulas, Pivot), Slides, Boards, Forms, Relational Database, Executable Notebook, Spec Studio Pro, **9 Non-Document Domains** (`workflow_*`, `flags_*`, `api_*`, `timeline_*`, `diagram_*`, `dashboard_*`, `design_*`, `issue_*`, `schedule_*`), Multi-Agent Collab (`collab_*`), Worktree isolation (`worktree_create` / `worktree_merge`), Live Bindings (`{{sheet!A1}}` & `{{nb!cell}}`), Linter, and headless SVG Visual Preview.
- **MCP Resources (`@mention` in chat):** `office://workspace/context`, `office://wiki/graph`, `office://bases/<sheetId>`, `office://unit/<unitId>`
- **5 Built-in Slash Prompts:** `office-weekly-report`, `office-audit-sheet`, `office-sprint-plan`, `office-wiki-organize`, `office-mindmap-roadmap`
- **Portable Agent Skill (`SKILL.md`):** `npx @barocss/office-sdk skill install --target claude|codex|cursor|antigravity`

---

## Eight Integrated Apps, One Real-Time Workspace

| App | Key Capabilities | File Formats |
| --- | --- | --- |
| **Docs & Wiki** | A4 paginated & continuous web modes, Markdown instant input rules (`# `, `[] `, `> `, `` ``` ``), `/` slash menu, real-time `[[` wikilink autocomplete, clickable inline wiki chips, page tree & live backlinks, Track Changes, CRDT `commentId` anchors, live Sheet embeds, tables | **DOCX** (Import & Export), Markdown, HTML, Print PDF |
| **Sheets & Bases** | 1,000×52 virtual-scrolled Canvas 2D grid with live agent lease overlays & AI provenance badges, 68 spreadsheet functions (`XLOOKUP`, `SUMIFS`, `INDEX/MATCH`, `SPARKLINE`, `PMT`, etc.), Formula Autocomplete, Format Painter, Borders, Freeze Panes, Conditional Formatting, Multi-Sheet Tabs, Pivot tables, live charts | **XLSX** (Import & Export), CSV, JSON |
| **Slides** | 16:9 canvas with smart guides, tables, live Sheet-bound SVG charts (`sourceUnitId`/`sourceRange`), 1-click 4 design themes, thumbnail DnD, Layers panel, master footer, split-screen **Presenter Console**, and Docs/Spec-to-Deck synthesis | **PPTX** (Import & Export), 2× PNG, Print PDF, SVG |
| **Boards** | Infinite dot-grid whiteboard & mindmap, marquee multi-select, **Section Frames** (group-drag & Presentation Tour), Mermaid import, workshop timer, dot voting, color auto-clustering, `⌘F` search, freehand pen, tidy tree Auto-Layout, and Flow-to-Board synthesis | **SVG**, 2× **PNG**, JSON |
| **Forms Pro** | Native `OFFICE_FORM_SCHEMA` CRDT builder (multi-page wizard, 4 templates, field DnD, URL pre-fill, conditional branching, regex validation), standalone respondent link (`?mode=fill`), atomic row append into linked `SheetUnit` or `DatabaseUnit`, live analytics charts & CSV export | Linked Sheet/DB rows + CSV |
| **Database (Bases v2)** | Native `OFFICE_DATABASE_SCHEMA` typed relational tables (9+ column types, Relations & Rollups), **5 interactive views (`Table · Kanban · Timeline · Calendar · Gallery`)**, Table Group-By, CSV Import/Export, visual filter builder & saved views | Native CRDT `.db` + CSV |
| **Notebook (SQL + JS)** | Native `OFFICE_NOTEBOOK_SCHEMA` executable data app: zero-dependency **SQL-over-Sheets/Database** (`INNER`/`LEFT JOIN`) + sandboxed **JS** + Markdown cells, Reactive Params & DAG auto-run, KPI/table/SVG/Pie chart outputs, `?mode=app` dashboard mode, and live **`{{nb-id!cellName}}`** bindings | Native CRDT `.nb` + Live Bindings |
| **Spec Studio Pro** | Native `OFFICE_SPEC_SCHEMA` Project Planning Hub: **Project Constitution & Non-Goals**, **5 templates (`PRD · UX Spec · RFC · Proposal · GTM`)**, **0–100% Readiness & Ambiguity Linter** + interactive **Clarification Queue**, `Given/When/Then` Acceptance Criteria, **live 6-App Embeds & Bidirectional Backlinks**, `REQ↔DB` sync, `Spec→Deck`, `Flow→Board`, **`?mode=review`** executive Sign-off mode, and 1-click **AI Coding Agent SDD Prompt Bundle** | Native CRDT `.spec` + Markdown SDD Bundle |

### Nine Non-Document Collaborative CRDT Apps (`v2.2.0`)

| App | Route | Key Capabilities & Exports |
| --- | --- | --- |
| **Workflow** | `/workflow/:id` | Interactive SVG DAG canvas, topological execution order, cycle/secret lint, **Pipeline YAML** export |
| **Feature Flags** | `/flags/:id` | Multi-env (`dev`/`staging`/`prod`) overrides, deterministic hash-bucket rollout evaluator, owner lint |
| **API Spec** | `/api/:id` | REST endpoint & auth scheme editor, duplicate-route lint, **OpenAPI 3.1.0 JSON** export |
| **Timeline** | `/timeline/:id` | Multi-track video/audio/subtitle scrubber, markers, overlap lint, **SRT** subtitle export |
| **Diagram** | `/diagram/:id` | Architecture / flowchart / sequence / ERD canvas with live **Mermaid** code sync |
| **Dashboard** | `/dashboard/:id` | 12-column KPI, status & chart grid with **live Sheet cell bindings** (`sheet-q4-rev!B5`) |
| **Design** | `/design/:id` | Artboard frames, UI layers, and **CSS custom property tokens** export |
| **Issue Tracker** | `/issue/:id` | 5-column sprint Kanban (`Backlog` → `Done`), priorities, assignees & story-point rollup |
| **Schedule** | `/schedule/:id` | Gantt bars, milestones, dependency checks, and **`.ics` iCalendar** export |

- **Multi-Agent Collaborative Editing (`office.collab` + `/api/collab/*` SSE):** Multiple AI agents edit one document or sheet concurrently without semantic trampling using TTL **2D Region Leases** (`range:B2:B5`, `block:1-3`), **`@agent` Handoff Comment Threads**, **Per-Agent Selective Rollback (`rollbackEdit`)**, **Cell-Level 3-Way Sheet Worktree Auto-Merge**, and live colored lease frames rendered right on the Sheets Canvas.
- **Cross-Unit Live Data Bindings:** Reference live sheet cells inside Docs and Slides with `{{sheet-q4-rev!B5:currency}}` — when numbers change in Sheets or new Form responses arrive, reports and slides update in 1 click without manual copy-paste.
- **Workspace File Manager (`⌘O`) + Dual-Look UI (`AI Space` & `Classic Office`) + `KO / EN` Language Toggle:** Create, rename, duplicate, and switch between any unit across all 8 apps instantly, with `⌘K` context-aware AI quick actions and 1-click 3-Agent Co-Editing demo.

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

## Published npm Packages (`v2.2.0`)

| Package | Role |
| --- | --- |
| [`@barocss/office-sdk`](https://www.npmjs.com/package/@barocss/office-sdk) | Unified OfficeSDK (8 Apps), Multi-Agent Collab (`office.collab`), Wiki Graph, Bases, Forms, Database, Notebook, Spec Studio, Worktrees, Plugins (`office.use`), Headless SVG Preview, 50+ Tool MCP Server & CLI |
| [`@barocss/office-core`](https://www.npmjs.com/package/@barocss/office-core) | Isomorphic `Workspace`, `DocUnit`, `SheetUnit`, LocalStorage & HTTP/SSE CRDT transports |
| [`@barocss/office-schemas`](https://www.npmjs.com/package/@barocss/office-schemas) | Versioned CRDT schemas for Docs, Sheets, Slides, Boards, Forms, Database, Notebook, Spec Studio, and Workspace metadata |
| [`@barocss/office-doc`](https://www.npmjs.com/package/@barocss/office-doc) | Native Docs editor, Markdown input rules, A4 pagination, Track Changes, DOCX/MD/HTML I/O |
| [`@barocss/office-sheet`](https://www.npmjs.com/package/@barocss/office-sheet) | 68-function formula engine, formatting, validation, Pivot, Bases extractor, XLSX/CSV I/O |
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
