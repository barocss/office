# BaroCSS Office (`barocss/office`)

**Open-Source Collaborative Office Suite & AI Agent Harness** — edit **Docs & Wiki**, **Sheets & Bases**, **Slides**, and **Boards** in the browser or directly from **Claude Code, OpenAI Codex, and Cursor** over standard MCP.

- **Live Demo & Docs:** [https://barocss.github.io/office/](https://barocss.github.io/office/)
- **Interactive SDK Playground:** [https://barocss.github.io/office/playground](https://barocss.github.io/office/playground)
- **Templates Showcase:** [https://barocss.github.io/office/showcase](https://barocss.github.io/office/showcase)
- **License:** MIT

---

## Connect Claude Code, OpenAI Codex, or Cursor in 1 Command

Every workspace file runs locally or over real-time CRDT sync — no cloud lock-in, no API keys required.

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

**Built-in MCP Surface:**
- **33 Tools:** Docs, Wiki Graph (`wiki_graph`, `wiki_create_page`), Sheets & Bases (`bases_list_records`, `bases_update_record`, 64 formulas, Pivot), Slides (tables, charts, themes, auto-fix layout), Boards (sticky notes, mindmap branching, auto-layout), Worktree isolation (`worktree_create` / `worktree_merge`), Live Bindings, Linter, and headless SVG Visual Preview.
- **MCP Resources (`@mention` in chat):** `office://workspace/context`, `office://wiki/graph`, `office://bases/<sheetId>`, `office://unit/<unitId>`
- **5 Built-in Slash Prompts:** `office-weekly-report`, `office-audit-sheet`, `office-sprint-plan`, `office-wiki-organize`, `office-mindmap-roadmap`
- **Portable Agent Skill (`SKILL.md`):** `npx @barocss/office-sdk skill install --target claude|codex|cursor|antigravity`

---

## Four Integrated Apps, One Real-Time Workspace

| App | Key Capabilities | File Formats |
| --- | --- | --- |
| **Docs & Wiki** | A4 paginated & continuous web modes, Markdown instant input rules (`# `, `[] `, `> `, `` ``` ``), `/` slash menu, real-time `[[` wikilink autocomplete, clickable inline wiki chips, page tree & live backlinks, Track Changes, tables & comments | **DOCX** (Import & Export), Markdown, HTML, Print PDF |
| **Sheets & Bases** | 1,000×52 virtual-scrolled grid, 64 spreadsheet functions (`XLOOKUP`, `SUMIFS`, `INDEX/MATCH`, `SPARKLINE`, `PMT`, etc.), Borders, Wrap Text, decimal controls, per-column checkbox filters (`▼`), Find & Replace (`⌘H`), right-click menu, Pivot tables, live charts, and **Bases 3-way view (`Grid | Kanban | Timeline Gantt` + Record Detail Drawer)** | **XLSX** (Import & Export), CSV, JSON |
| **Slides** | 16:9 canvas with smart guides, tables, live SVG charts, 1-click 4 design themes, split-screen **Presenter Console** (live next slide, elapsed timer, adjustable speaker notes), and Docs-to-Deck synthesis | **PPTX** (Import & Export), 2× PNG, Print PDF, SVG |
| **Boards** | Infinite dot-grid whiteboard & mindmap, marquee multi-select, **Section Frames** (group-drag), freehand pen drawing, shapes & text labels, interactive connector labels/styles, tidy tree Auto-Layout, minimap, and real-time collaborator cursors | **SVG**, 2× **PNG**, JSON |

- **Cross-Unit Live Data Bindings:** Reference live sheet cells inside Docs and Slides with `{{sheet-q4-rev!B5:currency}}` — when numbers change in Sheets, reports and slides update in 1 click without manual copy-paste.
- **Safe AI Drafts (`OfficeWorktree`):** AI agents edit inside isolated worktrees, run formula/layout Lint and headless SVG preview, and merge cleanly with 3-way conflict detection.
- **Dual-Look UI (`AI Space` & `Classic Office`) + `KO / EN` Language Toggle:** Switch instantly between a calm minimalist canvas and a full desktop ribbon, plus `⌘K` context-aware AI quick actions.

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
office.sheet("sheet-rev").setTable("A1", [
  ["Product", "Revenue"],
  ["Docs", 48_000_000],
  ["Sheets", 35_000_000],
  ["Total", "=SUM(B2:B3)"],
]);

// Safe isolated draft (Git worktree style)
const draft = createOfficeWorktree(ws, { title: "Update Q4 summary", author: "agent" });
draft.sdk.doc("doc-report").appendSection({
  heading: "Q4 Highlights",
  body: "Total revenue reached {{sheet-rev!B4:currency}}.",
});
draft.sdk.syncBindings();

const report = draft.diff();
if (report.lint.ok) draft.mergeInto(ws);
```

---

## Published npm Packages

| Package | Role |
| --- | --- |
| [`@barocss/office-sdk`](https://www.npmjs.com/package/@barocss/office-sdk) | Unified OfficeSDK, Wiki Graph, Bases, Boards Pro, Worktrees, Plugins (`office.use`), Headless SVG Preview, 33-Tool MCP Server & CLI |
| [`@barocss/office-core`](https://www.npmjs.com/package/@barocss/office-core) | Isomorphic `Workspace`, `DocUnit`, `SheetUnit`, LocalStorage & HTTP/SSE CRDT transports |
| [`@barocss/office-schemas`](https://www.npmjs.com/package/@barocss/office-schemas) | Versioned CRDT schemas for Docs, Sheets, Slides, Boards, and Workspace metadata |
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

# Optional: start the live HTTP/SSE sync + Presence + MCP server (http://127.0.0.1:5420)
npm run dev:server
```

### Self-Host with Docker (1 Command)

Serves the full Web Office UI, real-time CRDT sync (`/api/docs`, `/api/sheets`), cross-device Presence (`/api/presence`), and HTTP MCP (`/api/mcp`) from a single container with durable JSONL storage:

```bash
docker compose up -d
# Open http://localhost:5420
```

---

## License

MIT © [BaroCSS](https://github.com/barocss/office)
