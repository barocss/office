# @barocss/office-sdk

## 2.2.0

### Minor Changes

- f6c9d91: Add 9 non-document collaborative CRDT domains (`workflow`, `flags`, `api`, `timeline`, `diagram`, `dashboard`, `design`, `issue`, `schedule`) with full SDK facades, linters, exporters (YAML, OpenAPI 3.1, SRT, Mermaid, CSS Tokens, Markdown, ICS), Stdio/HTTP MCP tools & `office://` resources, EN/KO Progressive Disclosure discovery, and headless SVG visual previews (`office.renderPreview`).

### Patch Changes

- Updated dependencies [f6c9d91]
  - @barocss/office-schemas@2.2.0
  - @barocss/office-core@2.2.0

## 1.3.0

### Minor Changes

- Release BaroCSS Office 1.3.0 — Multi-Agent Collaborative Editing:
  - MultiAgentCoordinator (`office.collab`): TTL semantic region leases with 2D range/block overlap detection, `@agent` inline handoff comment threads, and per-agent attribution + selective rollback (`runAsAgent` / `rollbackEdit`)
  - Cell-level 3-way Sheet Worktree auto-merge for parallel agents editing disjoint cells
  - 7 new Multi-Agent MCP tools (`collab_claim_lease`, `collab_release_lease`, `collab_list_leases`, `collab_add_comment`, `collab_list_comments`, `collab_resolve_comment`, `collab_audit_log`) — 43 total MCP tools
  - Topbar Agents coordination popover, live floating lease indicator pills, 1-click 3-Agent Live Simulation in `⌘K` & `/playground`, and full KO/EN Multi-Agent architecture docs

### Patch Changes

- Updated dependencies
  - @barocss/office-schemas@1.3.0
  - @barocss/office-core@1.3.0
  - @barocss/office-doc@1.3.0
  - @barocss/office-sheet@1.3.0
  - @barocss/office-slide@1.3.0

## 1.2.0

### Minor Changes

- Release BaroCSS Office 1.2.0:
  - 5th Office App: Forms (/form/:id, FormFacade, 7 field types, live submission auto-appending into linked SheetUnit, summary analytics, and 3 new MCP tools -> 36 MCP tools)
  - Workspace File Manager (⌘O): create, rename, duplicate, search, filter, and delete files across Docs, Sheets, Slides, Boards, and Forms
  - 100% Korean/English (KO / EN) localization across all 14 engineering Docs pages, Templates showcase (with Forms template), Changelog, and Live SDK Playground

### Patch Changes

- Updated dependencies
  - @barocss/office-schemas@1.2.0
  - @barocss/office-core@1.2.0
  - @barocss/office-doc@1.2.0
  - @barocss/office-sheet@1.2.0
  - @barocss/office-slide@1.2.0

## 1.1.0

### Minor Changes

- Release BaroCSS Office 1.1.0:
  - Sheets 1,000×52 true viewport-virtualized Canvas 2D grid with sticky headers, freeze panes, O(log N) binary-search hit testing, and 500-row ⌘K demo dataset
  - Global KO / EN language toggle persisted via localStorage & ?lang=en|ko across Landing and Editor topbars
  - Rewritten root & SDK READMEs, GitHub Actions CI workflow, and single-container Docker self-hosting with static SPA serving

### Patch Changes

- Updated dependencies
  - @barocss/office-schemas@1.1.0
  - @barocss/office-core@1.1.0
  - @barocss/office-doc@1.1.0
  - @barocss/office-sheet@1.1.0
  - @barocss/office-slide@1.1.0

## 1.0.0

### Major Changes

- Release BaroCSS Office 1.0.0 GA:
  - **Multi-User Real-Time Collaboration & Presence**: Added `/api/presence/:unitId` (`GET`, `POST`, `SSE /stream`) in `@doc-office/server`, dual-transport `useUnitPresence` (BroadcastChannel + HTTP/SSE), editable collaborator display name, active peer list, share link copy, and 1-click side-by-side multi-tab test.
  - **Complete Bidirectional Office Formats (DOCX · XLSX · PPTX)**: Added native OpenXML PowerPoint importer (`pptxBytesToSlideNodes` in `@barocss/office-slide`, `SlideFacade.importPptxBytes` in `@barocss/office-sdk`, and `PPTX 열기` in `SlideStage.tsx`) preserving slide backgrounds, text boxes, shapes, native tables, and speaker notes.
  - **Context-Aware `⌘K` AI Command Palette**: Non-intrusive deterministic AI workflows tailored to each active app (Docs summary callout, Sheets data-bar styling, Slides auto-fix & themes, Boards auto-layout & brainstorming frames, Context Pack JSON copy, and Claude/Codex MCP setup commands).

### Patch Changes

- Updated dependencies
  - @barocss/office-schemas@1.0.0
  - @barocss/office-core@1.0.0
  - @barocss/office-doc@1.0.0
  - @barocss/office-sheet@1.0.0
  - @barocss/office-slide@1.0.0

## 0.9.0

### Minor Changes

- Release BaroCSS Office 0.9.0 (Docs Writing Flow + Slides Presenter Pro):
  - **Docs Writing Flow**: Markdown instant input rules (`# `, `## `, `### `, `- `, `* `, `1. `, `[] `, `> `, `` ``` ``, `--- ` + `matchMarkdownInputRule` export), real-time `[[` wikilink autocomplete popup with instant new-page creation (`WikiLinkMenuState` & `completeWikiLink`), and clickable inline `.doc-wikilink-chip` pills inside document prose.
  - **Slides Presenter Pro**: Split-screen Presenter Console (`발표자 보기 (P)`) featuring live scaled Next Slide preview, Elapsed Timer & Wall Clock, and live-editable Speaker Notes with `A-`/`A+` font scaling; 1-click 4-theme switcher in Classic ribbon & `SlideFacade.applyTheme()`; plus 2× high-DPI PNG slide export and Print/PDF deck export.

### Patch Changes

- Updated dependencies
  - @barocss/office-schemas@0.9.0
  - @barocss/office-core@0.9.0
  - @barocss/office-doc@0.9.0
  - @barocss/office-sheet@0.9.0
  - @barocss/office-slide@0.9.0

## 0.8.0

### Minor Changes

- Release BaroCSS Office 0.8.0 (Boards Pro v2 + Sheets Excel-Grade v2):
  - **Boards Pro v2**: Tool modes (`Select V`, `Hand H`, `Pen P`, `Connect C`), marquee multi-select + batch move/align/duplicate/copy-paste (`⌘C`/`⌘V`), CRDT Section Frames (moving a frame moves all cards inside), Freehand Pen Drawing, basic shapes (Rectangle/Ellipse/Diamond) & frameless Text labels, interactive connector mini-bar (inline label pills, curved/straight/elbow, dashed, delete), right-click context menu, and high-DPI 2× PNG export alongside upgraded SVG export.
  - **Sheets Excel-Grade v2**: Cell Borders (`all`, `outer`, `bottom`, `bottom-double`, `top-bottom`), Canvas 2D multi-line Wrap Text, decimal precision controls (`.0←`/`.00→` + `adjustNumberFormatDecimals`), Find & Replace (`⌘H`), Excel-style per-column checkbox filter popover (`▼`), and 13-action right-click context menu for cells, rows, and columns.

### Patch Changes

- Updated dependencies
  - @barocss/office-schemas@0.8.0
  - @barocss/office-core@0.8.0
  - @barocss/office-doc@0.8.0
  - @barocss/office-sheet@0.8.0
  - @barocss/office-slide@0.8.0

## 0.7.0

### Minor Changes

- Release BaroCSS Office 0.7.0:
  - **Bases Project Tracker**: 3-way view switcher (Grid, Kanban, Timeline/Gantt with +/-1d date shifting & status filters) plus live CRDT Record Detail Drawer in `SheetStage` and `extractBaseDataset` in `@barocss/office-sheet`.
  - **Office Wiki**: Knowledge graph engine (`buildWikiGraph`), hierarchical page tree, `[[wikilinks]]`, bidirectional backlinks, broken-link 1-click creation, and `/` slash wikilink command.
  - **Claude / Codex / Cursor First-Class MCP**: Standard MCP `resources` (`office://workspace/context`, `office://wiki/graph`, `office://bases/<id>`, `office://unit/<id>`), 5 built-in `prompts`, 33 tools across Stdio & HTTP MCP, and 1-command `npx @barocss/office-sdk setup --client claude|codex|cursor|antigravity --write` CLI.

### Patch Changes

- Updated dependencies
  - @barocss/office-schemas@0.7.0
  - @barocss/office-core@0.7.0
  - @barocss/office-doc@0.7.0
  - @barocss/office-sheet@0.7.0
  - @barocss/office-slide@0.7.0

## 0.6.0

### Minor Changes

- Live SDK Playground, Pro Boards Auto-Layout & Minimap, Multi-Tab Presence & 29 MCP Tools (`0.6.0`):
  
  - **Live SDK Playground (`/playground`)**: zero-backend browser sandbox executing real `@barocss/office-core` + `@barocss/office-sdk` presets (Mindmap Auto-Layout, Formula & Doc Sync, AI Worktree PR, Plugin API `office.use`) with real-time SVG, JSON, and Lint output.
  - **Pro Boards (`BoardStage` & `BoardFacade`)**: added tidy left-to-right mindmap tree `autoLayout()`, standalone `exportSvg()`, `Tab` child branching, `Enter` sibling branching, `⌘D` duplicate, compact interactive bottom-right Minimap, and MCP tool #29 (`board_auto_layout`).
  - **Real-Time Multi-Tab Presence (`BroadcastChannel`)**: topbar active collaborator avatars, live multiplayer cursors on infinite Boards, and remote collaborator cell selection rings on Canvas 2D Sheets.

### Patch Changes

- Updated dependencies
  - @barocss/office-schemas@0.6.0
  - @barocss/office-core@0.6.0
  - @barocss/office-doc@0.6.0
  - @barocss/office-sheet@0.6.0
  - @barocss/office-slide@0.6.0

## 0.5.0

### Minor Changes

- Univer.ai Multi-Page Site, 64-Function Formula Engine, BoardFacade & 28 MCP Tools (`0.5.0`):
  
  - **Multi-Page Official Website & Documentation Hub**: zero-gradient Swiss-minimal `/`, 13-page `/docs/*` hub with instant search & TOC, interactive `/showcase` template gallery (6 real CRDT templates that launch live in 1 click), and `/changelog` release timeline.
  - **Sheets 64-Function AST Formula Engine & UI**: added 24 Excel/Univer functions (`XLOOKUP`, `IFS`, `SWITCH`, `SUMPRODUCT`, `COUNTIFS`, `AVERAGEIFS`, `COUNTBLANK`, `STDEV`, `VAR`, `ROUNDUP`, `ROUNDDOWN`, `INT`, `SIGN`, `LOG`, `LN`, `SUBSTITUTE`, `TEXTJOIN`, `FIND`, `PROPER`, `REPT`, `TODAY`, `DATE`, `YEAR`, `MONTH`, `DAY`, `ISBLANK`, `ISNUMBER`, `ISTEXT`, `ISERROR`) + interactive Named Ranges Name Box + Cell Memo editor popover.
  - **Docs Slash Menu Keyboard UX**: ArrowUp/ArrowDown/Enter/Escape navigation + live Sheet binding slash command + reading-time status bar.
  - **BoardFacade & 28 MCP Tools**: added `office.board(unitId)` (`BoardFacade`) and expanded Stdio & HTTP MCP to 28 tools including `board_add_sticky`, `board_add_mindmap_node`, `board_connect`, `sheet_set_validation`, `office_list_plugins`, `doc_read`, `doc_replace_text`, `sheet_read_range`, `slide_autofix`.

### Patch Changes

- Updated dependencies
  - @barocss/office-schemas@0.5.0
  - @barocss/office-core@0.5.0
  - @barocss/office-doc@0.5.0
  - @barocss/office-sheet@0.5.0
  - @barocss/office-slide@0.5.0

## 0.4.0

### Minor Changes

- Univer 1.0 Next Wave (`0.4.0`):
  
  - **OfficeSDK Plugin / Extension Hooks API (`office.use(plugin)`)**: register custom spreadsheet formula functions (`SafeFormulaEvaluator` `customFunctions` support), custom domain lint rules, custom AI/MCP tools (`listPluginTools()` / `invokePluginTool()`), and lifecycle `setup` hooks.
  - **Univer Boards-style CRDT Infinite Whiteboard & Mindmap (`/board/:id`)**: full-bleed infinite dot-grid canvas with sticky notes, mindmap nodes, collision-aware child branching, live curved Bezier magnetic connectors, resize/recolor mini-bar, and full CRDT undo/redo.
  - **Official Site GitHub Pages Deployment Workflow**: added `.github/workflows/deploy-site.yml` with `VITE_BASE_PATH` SPA routing (`404.html` fallback) and updated Landing Site showcasing all 4 editors (`Docs`, `Sheets (+Bases)`, `Slides`, `Boards`) and `office.use(plugin)`.

### Patch Changes

- Updated dependencies
  - @barocss/office-schemas@0.4.0
  - @barocss/office-core@0.4.0
  - @barocss/office-doc@0.4.0
  - @barocss/office-sheet@0.4.0
  - @barocss/office-slide@0.4.0

## 0.3.0

### Minor Changes

- Univer-class v0.3.0 evolution:
  
  - **Sheets Data Validation (`@barocss/office-schemas`, `@barocss/office-sheet`, `@barocss/office-sdk`)**: CRDT `validation` field (`list`, `checkbox`, `number` range), Canvas 2D dropdown chips & interactive checkbox toggle, floating dropdown picker, and `SHEET_VALIDATION_VIOLATION` detection in `lintSheetUnit()`.
  - **Named Ranges & Fluent `SheetRangeFacade`**: Formula engine `namedRanges` support (`=SUM(Q4_REV)`) and Univer-style fluent `office.sheet(id).range("B2:B4").setValues().setStyle().setValidation()` API.
  - **Univer Bases Grid ↔ Kanban Multi-View**: Live bidirectional Kanban Board rendered directly over CRDT `SheetUnit` with drag-and-drop & 1-click lane moves and row creation.
  - **Portable Agent Skills (`@barocss/office-sdk`)**: Version-matched `skills/barocss-office/SKILL.md` bundled in npm package with `office skill show` and `office skill install --target claude|codex|cursor|antigravity`.

### Patch Changes

- Updated dependencies
  - @barocss/office-schemas@0.3.0
  - @barocss/office-core@0.3.0
  - @barocss/office-doc@0.3.0
  - @barocss/office-sheet@0.3.0
  - @barocss/office-slide@0.3.0

## 0.2.0

### Minor Changes

- Major evolution across Docs, Sheets, Slides, Headless SDK, and AI Agent Harness:
  
  - **Docs (`@barocss/office-doc`)**: Notion-style block gutter handles (`+`/`⋮⋮`), drag-to-reorder & block conversion CRDT ops, table edge quick-add row/column, native `doc-sync` link span flattening + inline link popover, code block language selector & 1-click copy header, image corner drag resize, live binding click-to-inspect popover, and per-hunk Track Changes accept/reject.
  - **Sheets (`@barocss/office-sheet`)**: Cross-sheet formula references (`'Sheet Name'!B2:B4`) with cross-sheet cycle detection, `SPARKLINE(range, "line"|"bar")`, 11 new Excel/business functions (`SUMIFS`, `AVERAGEIF`, `INDEX`/`MATCH`, `PMT`, `NPV`, `LEFT`/`RIGHT`/`MID`/`TRIM`/`MOD`), Pivot Summary engine + UI, formula reference extractor + point-and-click formula builder, threshold conditional formatting (`gt:`/`lt:`), and dual row/column freeze panes.
  - **Slides (`@barocss/office-slide`)**: Native inline-editable Data Table (`table`) + OpenXML `<a:tbl>` PPTX export, native live SVG Chart (`bar`/`line`/`pie`), magnetic smart shape connectors (`fromId`/`toId`), Figma-style equal-spacing distance guides (`spacings`), live drag geometry HUD, and Presentation Mode progress bar + speaker notes next-slide preview.
  - **SDK & AI Agent Harness (`@barocss/office-sdk`)**: Cross-Unit Live Data Binding (`{{sheetId!CellRef:format}}`), Worktree 3-way conflict detection, unified cross-unit search & `contextPack`, Doc-to-Deck synthesis, isomorphic Stdio MCP server (`@barocss/office-sdk/stdio`), and 23 MCP tools (`office_pivot`, `office_batch`, `slide_add_table`, `slide_add_chart`, etc.).

### Patch Changes

- Updated dependencies
  - @barocss/office-schemas@0.2.0
  - @barocss/office-core@0.2.0
  - @barocss/office-doc@0.2.0
  - @barocss/office-sheet@0.2.0
  - @barocss/office-slide@0.2.0

## 0.1.1

### Patch Changes

- Prepare the first CI release with npm Trusted Publishing and provenance. Update package documentation to reflect the published npm packages.
- Updated dependencies
  - @barocss/office-schemas@0.1.1
  - @barocss/office-core@0.1.1
  - @barocss/office-doc@0.1.1
  - @barocss/office-sheet@0.1.1
  - @barocss/office-slide@0.1.1

## 0.1.0

- Initial public release.
