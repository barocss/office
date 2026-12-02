# `@barocss/office-sdk`

Unified TypeScript SDK (**8 Apps**: Docs, Sheets, Slides, Boards, Forms, Relational Database, Executable SQL/JS Notebook with Params/DAG, **Spec Studio Pro** with Project Constitution, Clarification Queue, `UX Spec`, `Flow→Board` & AI Agent SDD Bundle), **Workspace Automations (`office.automations`)**, **Progressive Disclosure MCP Server (5 core tools in `--toolset compact` covering 66+ capabilities)**, **Multi-Agent Collaborative Editing (`office.collab`)**, Cell-Level 3-Way Worktrees, Wiki Graph, Plugin API, and CLI for **BaroCSS Office**.

- **Website & Docs:** [https://barocss.github.io/office/](https://barocss.github.io/office/)
- **Multi-Agent Guide:** [https://barocss.github.io/office/docs/ai/multi-agent](https://barocss.github.io/office/docs/ai/multi-agent)
- **Repository:** [https://github.com/barocss/office](https://github.com/barocss/office)

## 1-Line MCP Setup (Claude Code · Codex · Cursor)

```bash
# Claude Code (.mcp.json)
npx @barocss/office-sdk setup --client claude --write

# OpenAI Codex CLI (.codex/config.toml)
npx @barocss/office-sdk setup --client codex --write

# Cursor (.cursor/mcp.json)
npx @barocss/office-sdk setup --client cursor --write

# Install portable Agent Skill (SKILL.md)
npx @barocss/office-sdk skill install --target claude
```

## Programmatic Usage

```ts
import { Workspace } from "@barocss/office-core";
import { createOffice, createOfficeWorktree } from "@barocss/office-sdk";

const ws = new Workspace({ actor: "agent" });
ws.createUnit({ id: "doc-1", kind: "doc", title: "Weekly Report" });
ws.createUnit({ id: "sheet-1", kind: "sheet", title: "KPIs" });
ws.createUnit({ id: "slide-1", kind: "slide", title: "Exec Deck" });
ws.createUnit({ id: "board-1", kind: "slide", title: "Roadmap Board" });
ws.createUnit({ id: "form-1", kind: "doc", title: "Customer Intake Form" });

const office = createOffice(ws);

// Multi-Agent region lease + audit record + selective rollback support
const { record } = office.collab.runAsAgent(
  { unitId: "sheet-1", actor: "finance-agent", scope: "range:B2:B5", intent: "Update Q4 revenue" },
  () => office.sheet("sheet-1").setCell("B2", 52_000_000, { numberFormat: "currency" }),
);

office.doc("doc-1").appendSection({
  heading: "Summary",
  body: "Current revenue: {{sheet-1!B2:currency}}",
});
office.syncBindings();

// Form submission auto-appends to a linked sheet and refreshes bindings
office.form("form-1").setSpec({
  title: "Customer Feedback",
  targetSheetId: "sheet-1",
  fields: [{ id: "company", label: "Company", type: "text", required: true }],
});

const draft = createOfficeWorktree(ws, { title: "Review deck", author: "claude" });
draft.sdk.slide("slide-1").applyTheme("executive-navy");
if (draft.diff().lint.ok) draft.merge();

// Roll back only finance-agent's edits if needed:
// office.collab.rollbackEdit(record.id);
```
