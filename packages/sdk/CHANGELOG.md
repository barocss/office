# @barocss/office-sdk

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
