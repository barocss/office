# DocOffice (`barocss/office`)

**AI-First Collaborative Office Suite (Docs · Sheets · Slides)** built natively on [`@barocss/doc-sync`](https://github.com/barocss/doc-sync) CRDT — combining a **Headless Office Harness for AI Agents** (Isomorphic SDK, Isolated Worktrees, Layout/Formula Linter, Headless SVG Visual Feedback, 15 Semantic MCP Tools & Agent CLI) with a **Dual-Look Web Editor (`AI Space` vs `Classic Office`)**.

---

## Core Architecture

- **Single CRDT Source of Truth (`@barocss/doc-sync`):** Zero secondary client DataStore. Every document, spreadsheet, and presentation deck runs directly on `@barocss/doc-sync` (0 patches required to upstream `doc-sync`).
- **Domain-Optimal Renderers:**
  - **Docs:** ProseMirror-free Native DOM Word Engine with A4 pagination, horizontal ruler, Table Pro (`colspan`/`rowspan`/column resize), Track Changes (`editing` / `suggesting` / `viewing`), LaTeX equations, TOC, footnotes, `@mention` chips, and bidirectional `.docx` / `.md` / `.html` I/O.
  - **Sheets:** Full-viewport Canvas 2D grid + DOM edit overlay, `SafeFormulaEvaluator` (25+ Excel functions: `SUM`, `AVERAGE`, `IF`, `IFERROR`, `SUMIF`, `COUNTIF`, `VLOOKUP`, `MEDIAN`, `&`, `^`, etc.), drag AutoFill with relative formula shifting, multi-sheet tabs, Freeze Panes, Cell Merge, Conditional Formatting (`databar` / `heat`), live SVG charts, and native `.xlsx` / `.csv` I/O.
  - **Slides:** Absolute-coordinate 16:9 Design Studio (1280×720), 8-handle resize & rotation, smart alignment snapping, multi-select marquee, direct text editing inside shapes, CRDT Group/Ungroup (`⌘G`/`⌘⇧G`), Lock/Hide, Layers Inspector, 5 Layout Templates, transitions, full-screen Presentation Mode with Speaker Notes, and native `.pptx` export.
- **Dual-Look UI (`?look=space` | `?look=classic`):**
  - **AI Space (`?look=space`):** Calm Claude Artifacts / Codex Space-inspired canvas — minimal essential toolbar, floating capsule dock & auto-hiding floating inspector in Slides, live range KPI pill in Sheets, borderless continuous editorial sheet with prominent Track Changes review in Docs.
  - **Classic Office (`?look=classic`):** Traditional full-power desktop Office workbench with docked formatting ribbons, Word A4 ruler/outline, full Excel toolbar, and always-docked Slides Inspector.
- **AI-First Office Harness:**
  - **Semantic Facade SDK (`@barocss/office-sdk`):** Intent-level `DocFacade`, `SheetFacade`, `SlideFacade` + `autoFixLayout()`.
  - **Isolated Worktree Drafts (`OfficeWorktree`):** AI agents branch all Docs/Sheets/Slides into a shadow workspace, run cross-unit `diff()` & `lint()`, and submit PR-style drafts that appear automatically in the browser's **AI Worktree PR Review Banner** for 1-click live SSE merge.
  - **Visual Feedback (`office_render_preview`):** Deterministic, zero-browser headless SVG renderer for Docs, Sheets, and Slides with optional Lint bounding-box overlays — available via SDK, MCP, HTTP (`/api/preview/:unitId.svg`), CLI, and browser `SVG` HUD.

---

## Monorepo Structure

```text
doc-office/
├── packages/
│   ├── schemas/          # Versioned CRDT schemas (Docs, Sheets, Slides, Workspace metadata)
│   ├── workspace-core/   # Isomorphic Workspace, DocUnit, SheetUnit, Local/Sync transports
│   ├── ai-harness/       # Proposal review queue, bounded read/preview, LLM tool runner
│   ├── view-doc/         # ProseMirror-free Native DOM Word engine, pagination, DOCX/MD/HTML
│   ├── view-sheet/       # Safe AST formula evaluator, formatting, CSV & OpenXML XLSX I/O
│   ├── view-slide/       # Absolute-coordinate slide CRDT model, templates, align, PPTX export
│   └── sdk/              # OfficeSDK Facades, Linter, Worktree, Headless SVG Renderer & Agent CLI
├── apps/
│   ├── server/           # Persistent HTTP/SSE CRDT sync server + MCP JSON-RPC 2.0 + Worktree/Preview API
│   └── web/              # Pure full-bleed React + Vite Office UI (AI Space & Classic Dual-Look)
└── scripts/
    └── build-packages.mjs
```

---

## Install from npm

Use Node.js 22.18 or later. All public packages use ES modules and include TypeScript declarations.

```bash
npm install @barocss/office-sdk @barocss/office-core
```

The Office packages and `@barocss/doc-sync` are published on npm at version 0.1.0. Use the commands above to install the SDK and workspace core.

```js
import {Workspace} from "@barocss/office-core";
import {createOffice} from "@barocss/office-sdk";

const workspace = new Workspace({actor: "example-agent"});
workspace.createUnit({id: "plan", kind: "doc", title: "Plan"});
const office = createOffice(workspace);
office.doc("plan").appendSection({heading: "Plan", body: "Prepare the first release."});
console.log(office.renderPreview("plan").svg);
workspace.dispose();
```

| npm package | Purpose |
|---|---|
| `@barocss/office-schemas` | Versioned CRDT schemas |
| `@barocss/office-core` | Workspaces, units, storage, and sync transports |
| `@barocss/office-ai-harness` | Edit proposals, previews, and AI tools |
| `@barocss/office-doc` | Document editing and import/export |
| `@barocss/office-sheet` | Spreadsheet formulas and import/export |
| `@barocss/office-slide` | Slide models, templates, and PPTX export |
| `@barocss/office-sdk` | SDK, linter, worktrees, SVG previews, and `office` CLI |

The server and web app are private workspace applications. They are not npm packages.

## Develop from source

After the dependencies are published, clone this repository and install from the lockfile. A sibling `doc-sync` checkout is not required.

```bash
git clone https://github.com/barocss/office doc-office
cd doc-office
npm ci
npm run build
npm run typecheck
npm test
npm run check:packages
npm run build:web
npm run dev:server
# In another terminal:
npm run dev:web
```

The server uses `http://127.0.0.1:5420`. The web app uses `http://127.0.0.1:5175`.

For a package change, run `npm run changeset`. Review pending versions with `npm run release:status`. Apply them with `npm run release:version`. Package `prepack` hooks rebuild JavaScript and declarations for the package and its workspace dependencies.

### Independent File Routes & Dual-Look URLs

| App | AI Space Look (Minimal Co-Editing) | Classic Office Look (Full Ribbon) |
|---|---|---|
| **Docs** | `http://127.0.0.1:5175/doc/doc-q4-plan?look=space` | `http://127.0.0.1:5175/doc/doc-q4-plan?look=classic` |
| **Sheets** | `http://127.0.0.1:5175/sheet/sheet-q4-rev?look=space` | `http://127.0.0.1:5175/sheet/sheet-q4-rev?look=classic` |
| **Slides** | `http://127.0.0.1:5175/slide/slide-exec?look=space` | `http://127.0.0.1:5175/slide/slide-exec?look=classic` |

---

## Headless Agent CLI & MCP Usage

Install the CLI with `npm install --global @barocss/office-sdk`. Start the private server from a source checkout. Then use `office` to connect over HTTP/SSE. For local development, use `node packages/sdk/dist/cli.js` in place of `office`.

```bash
# List workspace units
office list

# Run structural, formula, and geometric layout linter
office lint

# Render headless visual SVG preview with Lint bounding-box overlay
office preview slide-exec --slide 0 --lint-overlay --out ./slide.svg
office preview sheet-q4-rev --lint-overlay --out ./sheet.svg
office preview doc-q4-plan --lint-overlay --out ./doc.svg

# Create an isolated AI Worktree PR, edit safely, and let a human review & merge in the browser
office mcp worktree_create '{"title":"Q4 KPI Update","author":"ai-agent"}'
office mcp slide_add_kpi_slide '{"unitId":"slide-exec","worktreeId":"<id>","title":"Q4 KPI","cards":[{"metric":"₩1.45억","label":"매출"}]}'
office worktree list
office worktree merge <id>
```

### Server Endpoints (`apps/server`)

- `GET /api/health` — Server status & loaded/persisted units
- `POST /api/mcp` — MCP JSON-RPC 2.0 endpoint (**15 tools**: `workspace_list`, `unit_read_slice`, `unit_preview_edits`, `unit_propose_edits`, `unit_apply_edits`, `unit_annotate`, `office_lint`, `office_render_preview`, `doc_append_section`, `sheet_set_range`, `slide_add_kpi_slide`, `worktree_create`, `worktree_list`, `worktree_merge`, `worktree_discard`)
- `GET /api/preview/:unitId.svg` — Live or Worktree headless SVG preview (`?worktreeId=&slideIndex=&lintOverlay=1`)
- `GET /api/worktrees` · `POST /api/worktrees/:id/merge` · `POST /api/worktrees/:id/discard` — Human PR review & atomic SSE merge
- `/api/docs/:id/*` — `@barocss/doc-sync` Protocol v3 HTTP/SSE sync
- `/api/sheets/:id/stream` · `/api/sheets/:id/ops` — `StructuralSheet` real-time SSE sync + JSONL persistence

## License

MIT. See [LICENSE](./LICENSE).
