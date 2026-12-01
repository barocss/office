# `@barocss/office-sdk`

Unified TypeScript SDK, 33-Tool MCP Server (Tools + Resources + Prompts), AI Worktree Isolation, Wiki Graph, Bases, Plugin API, and CLI for **BaroCSS Office**.

- **Website & Docs:** [https://barocss.github.io/office/](https://barocss.github.io/office/)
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

const office = createOffice(ws);
office.sheet("sheet-1").setCell("B2", 52_000_000, { numberFormat: "currency" });
office.doc("doc-1").appendSection({
  heading: "Summary",
  body: "Current revenue: {{sheet-1!B2:currency}}",
});
office.syncBindings();

const draft = createOfficeWorktree(ws, { title: "Review deck", author: "claude" });
draft.sdk.slide("slide-1").applyTheme("executive-navy");
if (draft.diff().lint.ok) draft.mergeInto(ws);
```
