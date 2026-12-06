import type {DocPage} from "./docs-data.ts";
import {NON_DOC_GROUP_EN, NON_DOC_PAGES_EN} from "./docs-data-non-doc.ts";

export const DOC_GROUPS_EN = [
    "Get Started",
    "Editors",
    NON_DOC_GROUP_EN,
    "AI Agents & MCP",
    "SDK & Extensions",
] as const;

export const DOC_PAGES_EN: DocPage[] = [
    {
        slug: "getting-started",
        group: "Get Started",
        badge: "Quickstart · Node 22+",
        title: "Quickstart",
        description: "Spin up a shared workspace with Docs, Sheets, Slides, Boards, and Forms — then wire live cross-unit bindings and MCP in three steps.",
        editorTarget: "doc",
        sections: [
            {
                id: "quickstart-steps",
                heading: "Three-step setup",
                steps: [
                    {
                        title: "Install core and SDK packages",
                        body: "Identical TypeScript ESM entrypoints run in both Node.js (v22.18+) and browsers with zero native binary dependencies.",
                        code: {
                            title: "Terminal",
                            lang: "bash",
                            body: `npm install @barocss/office-core @barocss/office-sdk`,
                        },
                    },
                    {
                        title: "Create a workspace and sync cross-unit bindings",
                        body: "Mount `doc` and `sheet` units inside a single `Workspace`, reference cells with `{{sheet!Cell}}`, and call `syncBindings()`.",
                        code: {
                            title: "quickstart.ts",
                            lang: "typescript",
                            body: `import { Workspace } from "@barocss/office-core";
import { createOffice } from "@barocss/office-sdk";

const ws = new Workspace({ actor: "alice" });
ws.createUnit({ id: "doc-q4", kind: "doc", title: "Q4 Report" });
ws.createUnit({ id: "sheet-q4", kind: "sheet", title: "Q4 Revenue" });

const office = createOffice(ws);

office.sheet("sheet-q4").setTable("A1", ["Product", "Revenue"], [
  ["Docs", 48_000_000],
  ["Sheets", 35_000_000],
  ["Total", "=SUM(B2:B3)"],
]);

office.doc("doc-q4").appendSection({
  heading: "Q4 Executive Summary",
  body: "Quarterly total revenue: {{sheet-q4!B4:currency}}",
});

office.syncBindings();
console.log(office.doc("doc-q4").readText());`,
                        },
                    },
                    {
                        title: "Connect an AI client or self-host via Docker",
                        body: "Generate a one-line MCP config for Claude Code, Codex, or Cursor, or run the web editor + collaborative sync server in a single Docker container.",
                    },
                ],
                codeTabs: [
                    {
                        label: "Claude Code",
                        lang: "bash",
                        body: `# Write .mcp.json (43 Tools · 4 Resources · 5 Prompts)
npx @barocss/office-sdk setup --client claude --write`,
                    },
                    {
                        label: "OpenAI Codex",
                        lang: "bash",
                        body: `# Write .codex/config.toml
npx @barocss/office-sdk setup --client codex --write`,
                    },
                    {
                        label: "Cursor",
                        lang: "bash",
                        body: `# Write .cursor/mcp.json
npx @barocss/office-sdk setup --client cursor --write`,
                    },
                    {
                        label: "Docker Self-Host",
                        lang: "bash",
                        body: `# Serve web app + HTTP/SSE sync + /api/mcp on port 5420
docker compose up -d`,
                    },
                ],
            },
            {
                id: "runtime-requirements",
                heading: "Runtime targets",
                cards: [
                    {
                        label: "NODE.JS",
                        title: "v22.18+ (Pure ESM)",
                        meta: "Zero native deps",
                        body: "Ships clean TypeScript ESM builds verified against `NodeNext` module resolution and `node --test`.",
                    },
                    {
                        label: "BROWSER",
                        title: "Canvas 2D + LocalStorage",
                        meta: "Offline-first",
                        body: "Runs without a backend using `LocalStorage` persistence and `BroadcastChannel` multi-tab sync.",
                    },
                ],
            },
        ],
    },
    {
        slug: "concepts",
        group: "Get Started",
        badge: "Core Architecture",
        title: "Core Concepts",
        description: "The shared CRDT state graph, unit boundaries, sync transports, and per-actor undo isolation contract.",
        sections: [
            {
                id: "architecture-overview",
                heading: "Workspace topology",
                paragraphs: [
                    "A `Workspace` is a single collaborative namespace containing typed `Unit` files. Because Docs, Sheets, Slides, Boards, and Forms live in the same state graph, cross-unit bindings (`{{sheet!B5}}`), wiki backlinks (`[[Page]]`), form-to-sheet ingestion, and full-text search resolve deterministically without external glue.",
                ],
                diagram: {
                    id: "architecture",
                    caption: "Five app unit layers (Docs/Sheets/Slides/Boards/Forms) inside one Workspace namespace with Multi-Agent Collab and three transport adapters",
                },
                cards: [
                    {
                        label: "CONTAINER",
                        title: "Workspace",
                        meta: "actor · storage · hub",
                        body: "Owns unit lifecycle (`createUnit`, `renameUnit`, `deleteUnit`, `openUnit`), snapshots, and actor identity.",
                    },
                    {
                        label: "DOCUMENT",
                        title: "Unit",
                        meta: "doc | sheet | slide",
                        body: "An independently addressable CRDT state unit with a unique `id`. Boards and Forms build cleanly atop `DocUnit`.",
                    },
                    {
                        label: "IDENTITY",
                        title: "Actor & Undo Isolation",
                        meta: "per-actor stack",
                        body: "Every mutation is tagged with an `actor` ID. Remote edits or AI merges never pollute the local user's [kbd:⌘Z] undo stack.",
                    },
                    {
                        label: "CONSISTENCY",
                        title: "Revision Base",
                        meta: "optimistic CAS",
                        body: "AI drafts (`OfficeWorktree`) record a `revisionBase` snapshot and reject conflicting merges via 3-way conflict checks.",
                    },
                ],
            },
            {
                id: "unit-matrix",
                heading: "Unit data models & I/O formats",
                interactive: "unit-inspector",
                table: {
                    headers: ["App", "Underlying Model", "Renderer / Views", "Round-Trip I/O"],
                    rows: [
                        ["Docs & Wiki", "`DocUnit` (block tree + inline marks)", "Native DOM · A4 pagination · Wiki tree", "DOCX (OpenXML), Markdown, HTML"],
                        ["Sheets & Bases", "`SheetUnit` (sparse cells + structural ops)", "1,000×52 virtual Canvas 2D · Kanban · Gantt", "XLSX (OpenXML), CSV, JSON"],
                        ["Slides", "`DocUnit` (slide frames + shapes/tables/charts)", "Absolute canvas · Split Presenter Console", "PPTX (OpenXML), 2× PNG, PDF, SVG"],
                        ["Boards", "`DocUnit` (frames · stickies · pen · edges)", "Infinite pan/zoom canvas · Mindmap tree", "SVG vector, 2× PNG, JSON"],
                        ["Forms", "`OFFICE_FORM_SCHEMA` (`form-field` CRDT) → `SheetUnit`", "Builder · Conditional Logic · `?mode=fill` · Charts", "Linked Sheet rows · CSV · Live Bindings"],
                    ],
                },
            },
            {
                id: "sync-modes",
                heading: "Persistence & sync boundaries",
                paragraphs: [
                    "The same `Workspace` API switches transparently between offline local mode, live HTTP/SSE collaboration, and headless JSON file persistence for AI agents.",
                ],
                table: {
                    headers: ["Mode", "Transport", "Persistence", "Best fit"],
                    rows: [
                        ["Local (Browser)", "`BroadcastChannel` (same-origin tabs)", "`BrowserLocalStorageAdapter`", "Zero-login browser editing · offline drafts"],
                        ["Live Server", "HTTP POST + SSE (`/api/docs`, `/api/sheets`, `/api/presence`, `/api/collab`)", "Append-only JSONL log + `collab-state.json`", "Real-time team collaboration · multi-agent lease broadcasts"],
                        ["Headless MCP", "Stdio JSON-RPC 2.0 or `/api/mcp`", "Single JSON file (`--file workspace.json`)", "Claude Code · Codex · CI automation"],
                    ],
                },
                callout: {
                    tone: "note",
                    title: "Undo isolation guarantee",
                    body: "AI Worktree merges and incoming SSE patches execute under remote actor identities. Pressing [kbd:⌘Z] reverts only the local user's last edit while keeping remote changes intact.",
                },
            },
        ],
    },
    {
        slug: "design-system",
        group: "Get Started",
        badge: "Design System · v1",
        title: "Design System v1",
        description: "Swiss-Minimal Neutral Zinc palette, Light & Dark `--ds-*` tokens, 9 shared primitives, and the Single-Line Topbar Invariant.",
        editorTarget: "doc",
        sections: [
            {
                id: "ds-overview",
                heading: "BaroCSS Office Design System v1 overview",
                paragraphs: [
                    "BaroCSS Office Design System v1 establishes a **Swiss-Minimal Neutral Zinc** visual grammar across all eight applications (Docs, Sheets, Slides, Boards, Forms, Database, Notebook, and Spec Studio Pro). A single CSS token source (`apps/web/src/ui/tokens.css`) and nine shared primitives (`apps/web/src/ui/primitives.tsx`) govern every editor chrome surface with uniform density, contrast, and focus behavior.",
                ],
                cards: [
                    {
                        label: "PALETTE",
                        title: "Swiss-Minimal Neutral Zinc",
                        meta: "Light & Dark",
                        body: "A restrained `#fafafa`–`#09090b` neutral scale paired 1:1 with `[data-theme=\"dark\"]` (Zinc 950) keeps focus squarely on user content.",
                    },
                    {
                        label: "ZERO COLOR CLUTTER",
                        title: "Disciplined Semantic Accents",
                        meta: "success · warn · danger",
                        body: "No decorative gradients or saturated chrome. Semantic hues are reserved strictly for 6px status dots (`ds-dot`), subtle status badges, and destructive actions.",
                    },
                    {
                        label: "PRIMITIVES",
                        title: "9 Shared UI Primitives",
                        meta: "apps/web/src/ui",
                        body: "`Button`, `IconButton`, `Badge`, `SegmentedControl`, `Toolbar`, `ToolbarDivider`, `DropdownMenu`, `Select`, and `Input` compose every bar and inspector.",
                    },
                    {
                        label: "INVARIANT",
                        title: "Single-Line Topbar Rule",
                        meta: "46px / 42px · nowrap",
                        body: "Toolbars never wrap (`white-space: nowrap`), allow at most one Primary CTA per surface, and fold secondary controls into `DropdownMenu` overflow.",
                    },
                ],
            },
            {
                id: "ds-live-preview",
                heading: "Live interactive token & primitives preview",
                paragraphs: [
                    "Toggle **Light / Dark** inside the sandbox below to test live `apps/web/src/ui/index.tsx` primitives, inspect `--ds-*` color tokens (click any swatch to copy `var(--ds-...)`), and interact with a live 42px single-line toolbar specimen.",
                ],
                interactive: "design-system-live",
            },
            {
                id: "ds-tokens",
                heading: "Design token reference (`--ds-*`)",
                paragraphs: [
                    "Components never hardcode hex values. Referencing `--ds-*` custom properties guarantees automatic, zero-flicker inversion whenever `:root[data-theme=\"dark\"]` is toggled.",
                ],
                table: {
                    headers: ["Token", "Light Value", "Dark Value (`[data-theme=\"dark\"]`)", "Usage Rule"],
                    rows: [
                        ["`--ds-bg-canvas`", "`#fafafa`", "`#09090b`", "Application backdrop and outer workspace rails"],
                        ["`--ds-bg-surface`", "`#ffffff`", "`#111113`", "Editor toolbars, cards, and default button surfaces"],
                        ["`--ds-bg-subtle`", "`#f4f4f5`", "`#18181b`", "SegmentedControl tracks, neutral badges, and active fills"],
                        ["`--ds-bg-hover` / `--ds-bg-active`", "`#f4f4f5` / `#e4e4e7`", "`#27272a` / `#3f3f46`", "Interactive button and menu item hover/pressed states"],
                        ["`--ds-border` / `--ds-border-strong`", "`#e4e4e7` / `#d4d4d8`", "`#27272a` / `#3f3f46`", "1px hairline dividers and hover-elevated strokes"],
                        ["`--ds-border-focus`", "`#18181b`", "`#fafafa`", "Keyboard `:focus-visible` 2px ring and active input borders"],
                        ["`--ds-text` / `--ds-text-secondary`", "`#09090b` / `#3f3f46`", "`#fafafa` / `#d4d4d8`", "Primary ink and secondary control labels"],
                        ["`--ds-text-muted` / `--ds-text-faint`", "`#71717a` / `#a1a1aa`", "`#a1a1aa` / `#71717a`", "Shortcut hints, metadata, and subtle captions"],
                        ["`--ds-primary` / `--ds-primary-fg`", "`#18181b` / `#ffffff`", "`#fafafa` / `#09090b`", "High-contrast monochrome primary CTA (1 per surface)"],
                        ["`--ds-success` / `--ds-success-bg`", "`#15803d` / `#f0fdf4`", "`#4ade80` / `rgba(34,197,94,0.14)`", "Synced status dots and passing check pills only"],
                        ["`--ds-warn` / `--ds-warn-bg`", "`#a16207` / `#fefce8`", "`#facc15` / `rgba(234,179,8,0.14)`", "Binding drift (`stale`) and pending review alerts only"],
                        ["`--ds-danger` / `--ds-danger-bg`", "`#b91c1c` / `#fef2f2`", "`#f87171` / `rgba(239,68,68,0.14)`", "Destructive actions, 409 conflicts, and error badges only"],
                        ["`--ds-info` / `--ds-info-bg`", "`#1d4ed8` / `#eff6ff`", "`#60a5fa` / `rgba(59,130,246,0.14)`", "Informational callouts and subtle status hints"],
                        ["`--ds-radius-xs / sm / md / lg / pill`", "`4px / 6px / 8px / 12px / 9999px`", "Same", "xs=kbd, sm=buttons/inputs, md=cards/popovers, lg=modals, pill=dots only"],
                        ["`--ds-h-topbar / subbar / btn-xs / sm / md`", "`46px / 42px / 24px / 28px / 32px`", "Same", "Shared vertical rhythm and control density scale across all apps"],
                    ],
                },
            },
            {
                id: "ds-components",
                heading: "Component inventory (9 shared primitives)",
                paragraphs: [
                    "All nine primitives are exported from the single barrel `apps/web/src/ui/index.tsx`. Avoid custom ad-hoc button styles in editors — compose toolbars and panels directly from these primitives.",
                ],
                table: {
                    headers: ["Component", "Key Props / Variants", "Height · Radius", "Recommended Use"],
                    rows: [
                        ["`Button`", "`variant`: `primary` · `secondary` · `subtle` · `ghost` · `danger`, `size`: `xs` · `sm` · `md`, `active`, `icon`, `rightIcon`", "`24 / 28 / 32px` · `6px`", "All text and icon actions (max 1 `primary` per surface)"],
                        ["`IconButton`", "`size`: `xs` · `sm`, `bordered`, `active`, `dot`: `success` · `warn` · `danger` · `dark`", "`24×24` / `28×28px` · `6px`", "Toolbar toggles, inspector triggers, and status-dot icon actions"],
                        ["`Badge`", "`tone`: `neutral` · `dark` · `success` · `warn` · `danger`, `dot`, `mono`", "`22px` · `4px`", "Unit kind tags, sync status, version numbers (`tabular-nums`)"],
                        ["`SegmentedControl`", "`options`, `value`, `onChange`, `fullWidth`, `ariaLabel` (per-option `icon` · `badge` · `dot`)", "`24px` item · `8px` track", "Mode switchers (Editor/Split/Preview), theme toggle, view tabs"],
                        ["`Toolbar`", "`left`, `center`, `right`, `className`, `style`", "`42px` (`--ds-h-subbar`)", "Editor subbars and panel headers — 3-slot single-line flex bar"],
                        ["`ToolbarDivider`", "No props (`aria-hidden=\"true\"`)", "`1×16px` hairline", "Visual separator between logical control groups"],
                        ["`DropdownMenu`", "`trigger`, `items` (`label` · `separator` · `item`), `align`: `left` · `right`, `width`", "Popover `8px` radius · `z-index: 9500`", "Overflow menus, export lists, checked options, keyboard hints"],
                        ["`Select`", "`value`, `onChange`, `options`, `ghost`, `ariaLabel`, `testId`", "`28px` · `6px`", "Compact native selects for font, zoom, or sort with custom chevron"],
                        ["`Input`", "Standard `InputHTMLAttributes<HTMLInputElement>`", "`32px` (`--ds-h-input`) · `6px`", "Search boxes, document titles, and modal form text fields"],
                    ],
                },
                code: {
                    title: "EditorSubbar.tsx",
                    lang: "typescript",
                    body: `import { Badge, Button, DropdownMenu, IconButton, Toolbar, ToolbarDivider } from "../ui/index.tsx";
import { MoreHorizontal, Plus, SlidersHorizontal } from "lucide-react";

export function EditorSubbar({ onPublish, onToggleInspector }: Props) {
  return (
    <Toolbar
      left={<><Badge mono>DOC</Badge><strong>Q4 Product Spec</strong><Badge tone="success" dot>Synced</Badge></>}
      right={
        <>
          <IconButton aria-label="Inspector" onClick={onToggleInspector}><SlidersHorizontal size={13} /></IconButton>
          <ToolbarDivider />
          <DropdownMenu
            trigger={({ toggle }) => <IconButton aria-label="More" onClick={toggle}><MoreHorizontal size={14} /></IconButton>}
            items={[{ id: "export", label: "Export DOCX", hint: "⇧⌘E", onSelect: () => {} }]}
          />
          <Button variant="primary" icon={<Plus size={12} />} onClick={onPublish}>Publish</Button>
        </>
      }
    />
  );
}`,
                },
            },
            {
                id: "ds-guardrails",
                heading: "Layout & responsive guardrails",
                paragraphs: [
                    "Four quantitative invariants prevent dense office toolbars from wrapping onto two lines or accumulating visual noise across viewports.",
                ],
                table: {
                    headers: ["Guardrail", "Value / Token", "Enforcement Criteria"],
                    rows: [
                        ["Global topbar height", "`46px` (`--ds-h-topbar`)", "Locks app switcher, breadcrumbs, collaboration presence, and theme toggle to one row"],
                        ["Editor subbar height", "`42px` (`--ds-h-subbar`)", "All `Toolbar` rows enforce `flex-wrap: nowrap` and `white-space: nowrap`"],
                        ["Default control density", "`28px` (`--ds-h-btn-sm`)", "Standard toolbar button, select, and icon button height (`24px` compact, `32px` forms/modals)"],
                        ["Responsive rail collapse", "`< 960px` breakpoint", "Below 960px viewport width, left/right inspector rails auto-collapse into overlay drawers"],
                        ["Single Primary CTA", "Max `1` per surface", "Reserve `variant=\"primary\"` for the single decisive action; keep sibling controls `secondary` or `ghost`"],
                    ],
                },
                callout: {
                    tone: "tip",
                    title: "Single-Line Topbar Invariant checklist",
                    body: "Before adding a new button to an editor subbar, move lower-frequency commands (export, history, advanced settings) into a `DropdownMenu` overflow so every toolbar holds its 42px single-line height and Zero Color Clutter discipline.",
                },
            },
        ],
    },
    {
        slug: "self-hosting",
        group: "Get Started",
        badge: "Self-Hosting · Docker + SQLite",
        title: "Self-Hosting Guide",
        description: "Deploy BaroCSS Office on your own server with a single `docker compose up -d` — complete with email + password login, Personal/Team/Company 3-tier workspaces, DB-issued AI agent MCP tokens (`bo_live_...`), and SQLite WAL persistence.",
        sections: [
            {
                id: "docker-quickstart",
                heading: "1-Command Docker Self-Hosting",
                paragraphs: [
                    "The production multi-stage `Dockerfile` (`node:24-slim`) builds every workspace package and compiles the web client with `VITE_APP_MODE=app npm run build:web`, so the self-hosted container launches directly in **full authenticated Multi-Workspace mode** rather than static marketing/demo mode.",
                    "No external database container is required: Node 24's built-in `node:sqlite` (WAL mode) persists workspaces, accounts, tokens, and audit logs on the named volume `barocss_office_data:/data`, with a built-in `HEALTHCHECK` against `http://127.0.0.1:5420/api/health`.",
                ],
                steps: [
                    {
                        title: "Clone the repository and configure optional .env",
                        body: "Sensible defaults are baked into `docker-compose.yml`, so `.env` is optional. Copy `.env.example` when you want to customize the host port, disable public signup, or enable HTTPS cookies.",
                        code: {
                            title: "Terminal",
                            lang: "bash",
                            body: `git clone https://github.com/barocss/office.git
cd office
cp .env.example .env`,
                        },
                    },
                    {
                        title: "Start everything with one command",
                        body: "`docker compose up -d` serves the SPA (`STATIC_DIR=/app/apps/web/dist`), real-time HTTP/SSE sync, and `/api/mcp` together on port `5420`.",
                        code: {
                            title: "Terminal",
                            lang: "bash",
                            body: `docker compose up -d`,
                        },
                    },
                    {
                        title: "Verify health and open the workspace",
                        body: "Once the container reports `healthy`, open `http://localhost:5420` to create your first Admin account.",
                        code: {
                            title: "Terminal",
                            lang: "bash",
                            body: `curl -fsS http://localhost:5420/api/health
# -> {"ok":true,...}`,
                        },
                    },
                ],
                codeTabs: [
                    {
                        label: "docker-compose.yml",
                        lang: "text",
                        body: `services:
  barocss-office:
    build: .
    image: barocss/office:latest
    ports:
      - "\${PORT:-5420}:5420"
    env_file:
      - path: .env
        required: false
    environment:
      HOST: "0.0.0.0"
      PORT: "5420"
      STATIC_DIR: "/app/apps/web/dist"
      OFFICE_STORAGE: "\${OFFICE_STORAGE:-sqlite}"
      OFFICE_DATA_DIR: "/data"
      OFFICE_AUTH_MODE: "\${OFFICE_AUTH_MODE:-accounts}"
      OFFICE_ALLOW_SIGNUP: "\${OFFICE_ALLOW_SIGNUP:-1}"
      COOKIE_SECURE: "\${COOKIE_SECURE:-0}"
    volumes:
      - barocss_office_data:/data
    restart: unless-stopped

volumes:
  barocss_office_data:`,
                    },
                    {
                        label: ".env (Production)",
                        lang: "bash",
                        body: `PORT=5420
OFFICE_STORAGE=sqlite
OFFICE_DATA_DIR=/data
OFFICE_AUTH_MODE=accounts
# Lock down public registration after creating your first Admin account
OFFICE_ALLOW_SIGNUP=0
# Always set to 1 behind an HTTPS reverse proxy (Nginx/Caddy/Traefik)
COOKIE_SECURE=1`,
                    },
                    {
                        label: "Caddyfile (HTTPS)",
                        lang: "text",
                        body: `office.example.com {
  reverse_proxy 127.0.0.1:5420 {
    flush_interval -1
  }
}`,
                    },
                ],
            },
            {
                id: "first-run-admin",
                heading: "First-Run Admin Setup & 3-Tier Workspaces",
                paragraphs: [
                    "When started with `OFFICE_AUTH_MODE=accounts`, visiting the app presents an email + password login and signup flow backed by HTTP-only session cookies. **The very first registered user is automatically promoted to Instance Admin**.",
                    "After onboarding your initial admin and team, set `OFFICE_ALLOW_SIGNUP=0` in `.env` and re-run `docker compose up -d` to switch to invite-only mode. Members can create and switch across three workspace governance tiers:",
                ],
                cards: [
                    {
                        label: "TIER 1 · PERSONAL",
                        title: "Personal Workspace",
                        meta: "Fast solo editing · direct agent writes",
                        body: "Built for individual drafts, notes, and scratchpads. AI agents can apply edits directly (`requireWorktreeForAgents: false`) and external sharing is enabled by default.",
                    },
                    {
                        label: "TIER 2 · TEAM",
                        title: "Team Workspace",
                        meta: "Teamspaces · role-based access",
                        body: "Organizes shared project teamspaces with `owner`, `admin`, `editor`, and `viewer` roles, `internal` default document classification, and customizable agent review policies.",
                    },
                    {
                        label: "TIER 3 · COMPANY",
                        title: "Company Workspace",
                        meta: "Worktree PR gate · Restricted isolation",
                        body: "Ships with enterprise governance defaults: AI writes are forced through Worktree PR review (`requireWorktreeForAgents: true`), `restricted` units are blocked from agents (`allowAgentAccessRestricted: false`), and `enforceSpecSignoff` + `orgConstitution` guardrails are active.",
                    },
                ],
                callout: {
                    tone: "tip",
                    title: "Post-install hardening checklist",
                    body: "1) Register your first Admin account → 2) Create your Team or Company workspace and review its governance policy → 3) Set `OFFICE_ALLOW_SIGNUP=0` and (behind HTTPS) `COOKIE_SECURE=1` in `.env`, then run `docker compose up -d`.",
                },
            },
            {
                id: "env-reference",
                heading: "Environment Variables Reference",
                paragraphs: [
                    "All self-hosting runtime flags and future Cloud SaaS migration settings are documented in `.env.example`.",
                ],
                table: {
                    headers: ["Variable", "Default", "Values & Description"],
                    rows: [
                        ["`OFFICE_STORAGE`", "`sqlite`", "`sqlite` (recommended, Node 24 built-in WAL database) or `json` (lightweight local dev). Planned: `postgres`"],
                        ["`OFFICE_DATA_DIR`", "`/data`", "Persistent directory storing `office.sqlite`, WAL files, and local workspace data (mounted to `barocss_office_data:/data`)"],
                        ["`OFFICE_AUTH_MODE`", "`accounts`", "`accounts` (email + password login, HTTP-only session cookies, multi-workspace RBAC) or `open` (isolated local dev only)"],
                        ["`OFFICE_ALLOW_SIGNUP`", "`1`", "`1` enables self-signup on the login screen (first user becomes Admin); `0` closes public signup for invite-only operation"],
                        ["`COOKIE_SECURE`", "`0`", "Set to `1` behind an HTTPS reverse proxy to require TLS on session cookies; keep `0` only on local HTTP / private LAN"],
                        ["`PORT`", "`5420`", "Host port published by `docker-compose.yml` (`${PORT:-5420}:5420`); internal container port remains `5420` for healthchecks"],
                        ["`OFFICE_API_KEY`", "*(unset)*", "Optional static Admin Bearer / `x-api-key` secret for headless scripts. For AI coding agents, prefer DB-issued `bo_live_...` tokens"],
                        ["`DATABASE_URL`", "*(roadmap)*", "Planned PostgreSQL connection string (`postgresql://...`) for horizontal multi-replica Cloud SaaS deployments"],
                        ["`BLOB_STORAGE`", "`local`", "Currently `local` under `OFFICE_DATA_DIR`. Planned: `s3` / `r2` object storage for uploads, exports, and snapshots"],
                    ],
                },
                callout: {
                    tone: "warning",
                    title: "TLS cookies & SSE streaming proxies",
                    body: "Always enable `COOKIE_SECURE=1` behind HTTPS termination, and disable proxy response buffering (`proxy_buffering off` in Nginx or `flush_interval -1` in Caddy) so real-time SSE and `/api/mcp` streams stay responsive.",
                },
            },
            {
                id: "agent-mcp-tokens",
                heading: "DB-Issued AI Agent MCP Tokens (`bo_live_...`)",
                paragraphs: [
                    "Rather than sharing static admin secrets, workspace admins mint scoped `bo_live_...` tokens in **Workspace Settings → Agent Tokens**. Tokens are stored hashed in SQLite, bound to a single workspace, role (`editor` or `viewer`), and MCP toolset (`compact`, `sheets,collab`, etc.), and can be revoked in one click.",
                    "Connecting Claude Code, OpenAI Codex, or Cursor with a `bo_live_...` bearer token syncs live with browser editors while enforcing workspace tier governance server-side.",
                ],
                codeTabs: [
                    {
                        label: "Claude Code (.mcp.json)",
                        lang: "json",
                        body: `{
  "mcpServers": {
    "barocss-office": {
      "type": "http",
      "url": "http://localhost:5420/api/mcp?toolset=compact",
      "headers": {
        "Authorization": "Bearer bo_live_your_scoped_token_here"
      }
    }
  }
}`,
                    },
                    {
                        label: "OpenAI Codex (.codex/config.toml)",
                        lang: "text",
                        body: `[mcp_servers.barocss-office]
url = "http://localhost:5420/api/mcp?toolset=compact"
bearer_token_env_var = "BAROCSS_OFFICE_TOKEN"

# Export your token in the shell before launching Codex:
# export BAROCSS_OFFICE_TOKEN="bo_live_your_scoped_token_here"`,
                    },
                    {
                        label: "Cursor (.cursor/mcp.json)",
                        lang: "json",
                        body: `{
  "mcpServers": {
    "barocss-office": {
      "url": "http://localhost:5420/api/mcp?toolset=compact",
      "headers": {
        "Authorization": "Bearer bo_live_your_scoped_token_here"
      }
    }
  }
}`,
                    },
                    {
                        label: "Verify (curl)",
                        lang: "bash",
                        body: `curl -fsS -X POST "http://localhost:5420/api/mcp?toolset=compact" \\
  -H "Content-Type: application/json" \\
  -H "Authorization: Bearer bo_live_your_scoped_token_here" \\
  -d '{"jsonrpc":"2.0","id":1,"method":"tools/list","params":{}}'`,
                    },
                ],
                bullets: [
                    "**Company Worktree PR enforcement (`requireWorktreeForAgents: true`)**: Write calls made with a `bo_live_...` token in a Company workspace are automatically staged inside isolated Worktree drafts/PRs so humans review and merge before live units mutate.",
                    "**Restricted document blocking (`allowAgentAccessRestricted: false`)**: Units classified as `restricted` (HR, legal, credentials, M&A) are hidden from `office_search`, `office_context_pack`, and direct reads for every AI agent token.",
                    "**Least-privilege & audit trail**: `viewer` tokens are limited to read-only MCP tools, `compact` mode exposes only 5 discovery/invocation tools (~88% token savings), and every invocation is logged in the workspace audit trail.",
                ],
            },
            {
                id: "backup-and-roadmap",
                heading: "SQLite WAL Backups & Cloud SaaS Roadmap",
                paragraphs: [
                    "Self-hosted deployments run `/data/office.sqlite` in **SQLite WAL (Write-Ahead Logging)** mode. Because live writes accumulate in `-wal`, never copy only `office.sqlite` while the server is running. Use Node 24's built-in `node:sqlite` `VACUUM INTO` command to capture an atomic, zero-downtime snapshot.",
                ],
                code: {
                    title: "Zero-downtime SQLite WAL backup & restore",
                    lang: "bash",
                    body: `# 1) Atomic online snapshot (uses built-in Node 24 node:sqlite inside the container)
mkdir -p ./backups
docker compose exec -T barocss-office node --input-type=module -e "
  import fs from 'node:fs';
  import { DatabaseSync } from 'node:sqlite';
  fs.rmSync('/data/office-backup.sqlite', { force: true });
  const db = new DatabaseSync('/data/office.sqlite');
  db.prepare('VACUUM INTO ?').run('/data/office-backup.sqlite');
  db.close();
"
docker compose cp barocss-office:/data/office-backup.sqlite ./backups/office-$(date +%Y%m%d-%H%M).sqlite

# 2) Restore by stopping the container and replacing office.sqlite (clearing old -wal/-shm)
docker compose stop barocss-office
docker compose run --rm -v "$(pwd)/backups:/backups" --entrypoint sh barocss-office -c '
  rm -f /data/office.sqlite-wal /data/office.sqlite-shm &&
  cp /backups/office-20261202-0900.sqlite /data/office.sqlite
'
docker compose start barocss-office`,
                },
                table: {
                    headers: ["Stage", "Storage & Blob Stack", "Target Scale & Capabilities"],
                    rows: [
                        ["Phase 1 · Self-Hosted (Current)", "`OFFICE_STORAGE=sqlite` + `BLOB_STORAGE=local` (`/data`)", "Single-node Docker, zero external DB ops, SQLite WAL comfortably serves teams and tens of thousands of units"],
                        ["Phase 2 · Multi-Replica HA", "`OFFICE_STORAGE=postgres` + `DATABASE_URL=postgresql://...`", "Horizontally scaled app nodes, read replicas, point-in-time recovery (PITR), managed RDS / Neon / Cloud SQL"],
                        ["Phase 3 · Cloud SaaS Blobs", "`BLOB_STORAGE=s3` or `r2` (`S3_BUCKET`, `S3_ENDPOINT`)", "Offloads binary attachments, DOCX/XLSX/PPTX exports, and CRDT snapshots to AWS S3 or Cloudflare R2"],
                    ],
                },
                callout: {
                    tone: "note",
                    title: "Clean upgrade path",
                    body: "The `DATABASE_URL` and `BLOB_STORAGE` keys documented in `.env.example` preserve the exact same workspace IDs, RBAC policies, and `bo_live_...` MCP token contracts — allowing self-hosted instances to grow into PostgreSQL + S3/R2 Cloud SaaS deployments without reconfiguring client tooling.",
                },
            },
        ],
    },
    {
        slug: "editors/docs",
        group: "Editors",
        badge: "Editor · Docs & Wiki",
        title: "Docs & Wiki",
        description: "Instant Markdown input rules, real-time `[[wikilink]]` graph & backlinks, per-hunk Track Changes, and DOCX OpenXML round-trip.",
        editorTarget: "doc",
        sections: [
            {
                id: "input-rules",
                heading: "Markdown input rules & Wiki shortcuts",
                paragraphs: [
                    "Typing Markdown prefixes followed by [kbd:Space] at the start of a line converts the paragraph into a structured CRDT block immediately. Typing `[[` anywhere opens the live wiki link picker.",
                ],
                shortcuts: [
                    {keys: ["#", "Space"], action: "Convert to Heading 1 (`heading1`) — same for `##`, `###`", context: "Line start"},
                    {keys: ["-", "Space"], action: "Bullet list (`bullet`) / `1.` numbered list", context: "Line start"},
                    {keys: ["[]", "Space"], action: "Task checklist (`task`) block", context: "Line start"},
                    {keys: [">", "Space"], action: "Blockquote (`quote`) / `` ``` `` code block / `---` divider", context: "Line start"},
                    {keys: ["[["], action: "Open wikilink autocomplete (`↑↓`, `Enter` to insert or create page)", context: "Anywhere"},
                    {keys: ["/"], action: "Slash block menu (table, callout, equation, page break)", context: "Empty block"},
                ],
            },
            {
                id: "wiki-and-track-changes",
                heading: "Wiki graph & Track Changes",
                cards: [
                    {
                        label: "WIKI GRAPH",
                        title: "Page Tree & Live Backlinks",
                        meta: "office.wikiGraph()",
                        body: "Switch the left panel between Outline and Wiki to inspect page hierarchy, incoming backlinks, and broken `[[links]]`.",
                    },
                    {
                        label: "TRACK CHANGES",
                        title: "Per-hunk Accept / Reject",
                        meta: "review mode",
                        body: "Insertions (`ins`) and deletions (`del`) are recorded cleanly as inline marks and can be accepted or rejected individually.",
                    },
                    {
                        label: "TABLES",
                        title: "Merged Cells & Column Widths",
                        meta: "colspan · rowspan",
                        body: "Clicking inside a table reveals the contextual table bar with [kbd:Tab] navigation and full DOCX export fidelity.",
                    },
                    {
                        label: "PAGINATION",
                        title: "Non-mutating A4 Print Layout",
                        meta: "view-layer split",
                        body: "Paginates long documents into A4 pages at render time without mutating the underlying CRDT block tree.",
                    },
                ],
            },
            {
                id: "doc-export",
                heading: "DOCX · Markdown · HTML export",
                code: {
                    title: "export-doc.ts",
                    lang: "typescript",
                    body: `const doc = office.doc("doc-q4-plan");

const md = doc.exportMarkdown();
const html = doc.exportHtml("Q4 Product Strategy");
const docxBytes = doc.exportDocxBytes(); // Uint8Array (.docx OpenXML)`,
                },
            },
        ],
    },
    {
        slug: "editors/sheets",
        group: "Editors",
        badge: "Editor · 1,000×52 Grid & Bases",
        title: "Sheets & Bases",
        description: "Viewport-virtualized Canvas 2D grid, 64-function safe AST formula engine, and live Grid / Kanban / Gantt view switching.",
        editorTarget: "sheet",
        sections: [
            {
                id: "virtual-canvas",
                heading: "1,000×52 viewport virtualization",
                paragraphs: [
                    "The `<canvas>` backing store is sized strictly to the **visible viewport** via `ResizeObserver` rather than the full 28,000px scroll height. Only `[visRowStart..visRowEnd]` × `[visColStart..visColEnd]` cells paint each frame, keeping scrolling locked at 60fps.",
                ],
                cards: [
                    {
                        label: "HIT TESTING",
                        title: "O(log N) Binary Search Mapping",
                        meta: "rowOffsets · colOffsets",
                        body: "Maps pointer clicks to cell coordinates using cumulative offset arrays while prioritizing pinned headers and frozen panes.",
                    },
                    {
                        label: "FORMULA ENGINE",
                        title: "64 Safe AST Functions",
                        meta: "no eval()",
                        body: "Evaluates `XLOOKUP`, `SUMIFS`, `INDEX/MATCH`, `PMT`, `NPV`, `SPARKLINE`, and cross-sheet references with cycle detection.",
                    },
                    {
                        label: "EXCEL PARITY",
                        title: "Borders · Wrap · Filters · Replace",
                        meta: "⌘H · Context Menu",
                        body: "Includes cell borders, wrap text, decimal precision (`.0←`/`.00→`), per-column checkbox filters (`▼`), and a 13-item context menu.",
                    },
                    {
                        label: "BASES VIEWS",
                        title: "Grid ↔ Kanban ↔ Gantt",
                        meta: "single source of truth",
                        body: "Flip any sheet into a Kanban board or Gantt timeline with ±1-day shifts and a right-hand record detail drawer.",
                    },
                ],
            },
            {
                id: "sheet-shortcuts",
                heading: "Key shortcuts",
                shortcuts: [
                    {keys: ["⌘K"], action: "Command palette — populate 500-row virtual scroll dataset or apply data bars", context: "Global"},
                    {keys: ["⌘F", "/", "⌘H"], action: "Find cells & batch Find/Replace", context: "Grid"},
                    {keys: ["="], action: "Start formula — click/drag other cells to insert 6-color highlighted refs", context: "Cell edit"},
                    {keys: ["Right Click"], action: "Insert/delete rows & cols, merge, borders, notes, auto-fit width", context: "Cell / Header"},
                ],
            },
            {
                id: "sheet-validation-code",
                heading: "Named Ranges & data validation",
                code: {
                    title: "sheet-validation.ts",
                    lang: "typescript",
                    body: `const sheet = office.sheet("sheet-q4-rev");

sheet.defineNamedRange("Q4_REV", "B2:B4");
sheet.range("D2:D4").setValidation({
  type: "list",
  options: ["Exceeded", "On Track", "At Risk"],
});

sheet.setCell("B5", "=SUM(Q4_REV)", {
  numberFormat: "currency",
  bold: true,
});`,
                },
            },
        ],
    },
    {
        slug: "editors/slides",
        group: "Editors",
        badge: "Editor · Presentations & PPTX",
        title: "Slides",
        description: "Editable tables & charts, equal-spacing snap guides, split-screen Presenter Console, 4 themes, and native PPTX round-trip.",
        editorTarget: "slide",
        sections: [
            {
                id: "slide-capabilities",
                heading: "Core specifications",
                cards: [
                    {
                        label: "PRESENTER CONSOLE",
                        title: "Split Presenter View ([kbd:P])",
                        meta: "Timer · Next Slide · Notes",
                        body: "Displays the current slide alongside a live next-slide preview, elapsed timer, clock, and resizable (`A-`/`A+`) speaker notes.",
                    },
                    {
                        label: "PPTX ROUND-TRIP",
                        title: "OpenXML Import & Export",
                        meta: "pptxBytesToSlideNodes()",
                        body: "Preserves backgrounds, text runs, shapes, native PowerPoint tables (`<a:tbl>`), and speaker notes (`notesSlides`) in both directions.",
                    },
                    {
                        label: "TABLES & CHARTS",
                        title: "Inline Tables & 3 Chart Kinds",
                        meta: "bar · line · pie",
                        body: "Double-click table cells to edit directly on canvas and update bar, line, or donut chart series live in the inspector.",
                    },
                    {
                        label: "THEMES & EXPORT",
                        title: "4 Themes · 2× PNG · Print PDF",
                        meta: "applyTheme()",
                        body: "Apply `clean-paper`, `executive-navy`, `slate-minimal`, or `warm-editorial` to a single slide or the entire deck.",
                    },
                ],
            },
            {
                id: "doc-to-deck",
                heading: "Doc-to-Deck synthesis & PPTX I/O",
                code: {
                    title: "slide-pipeline.ts",
                    lang: "typescript",
                    body: `// 1. Synthesize slides from a Doc outline + live Sheet KPI bindings
const res = office.generateDeckFromDoc({
  docUnitId: "doc-q4-plan",
  slideUnitId: "slide-exec",
  theme: "executive-navy",
});

// 2. Auto-fix overlaps and export native .pptx bytes
const slide = office.slide("slide-exec");
slide.autoFixLayout();
const pptxBytes = slide.exportPptxBytes();

// 3. Re-import an external .pptx back into the workspace
await slide.importPptxBytes(pptxBytes, { replace: true });`,
                },
            },
        ],
    },
    {
        slug: "editors/boards",
        group: "Editors",
        badge: "Editor · Infinite Canvas",
        title: "Boards",
        description: "Infinite pan/zoom whiteboard with marquee multi-select, container section frames, freehand pen, and collision-free mindmaps.",
        editorTarget: "board",
        sections: [
            {
                id: "board-tools",
                heading: "Tool modes & shortcuts",
                shortcuts: [
                    {keys: ["V"], action: "Select tool — drag empty canvas for marquee multi-select, [kbd:Shift]+click toggle", context: "Canvas"},
                    {keys: ["H"], action: "Pan tool — [kbd:Space]+drag or trackpad scroll", context: "Canvas"},
                    {keys: ["P"], action: "Freehand pen — create vector polyline strokes", context: "Canvas"},
                    {keys: ["C"], action: "Connector tool — click any edge to add labels, switch curved/straight/elbow/dashed", context: "Cards"},
                    {keys: ["Tab", "/", "Enter"], action: "Branch child / sibling mindmap node (collision-avoiding placement)", context: "Selected node"},
                    {keys: ["⌘D", "/", "⌘C", "⌘V"], action: "Duplicate / multi-card copy & paste", context: "Selection"},
                ],
            },
            {
                id: "board-features",
                heading: "Structured frames & Auto-Layout",
                cards: [
                    {
                        label: "SECTION FRAMES",
                        title: "Container Section Frames",
                        meta: "group movement",
                        body: "Dragging a section frame automatically moves every sticky note and card positioned inside its bounds.",
                    },
                    {
                        label: "AUTO LAYOUT",
                        title: "Tidy Tree Auto-Layout",
                        meta: "board.autoLayout()",
                        body: "Arranges hierarchical mindmap branches left-to-right with zero overlap from the UI, `⌘K`, or MCP `board_auto_layout`.",
                    },
                ],
            },
        ],
    },
    {
        slug: "editors/forms",
        group: "Editors",
        badge: "Editor · Data Collection",
        title: "Forms",
        description: "Build structured intake forms that append every submission straight into a linked SheetUnit and refresh bound Docs & Slides.",
        editorTarget: "form",
        sections: [
            {
                id: "form-lifecycle",
                heading: "Collect → Aggregate → Report lifecycle",
                paragraphs: [
                    "`FormFacade` stores a versioned `FormSpec` inside a `DocUnit` and links it to any `SheetUnit` (`targetSheetId`). Every submission validates required fields, appends a timestamped row to the target sheet, and runs `syncBindings()` so executive reports and slides stay up to date automatically.",
                ],
                cards: [
                    {
                        label: "FIELD TYPES",
                        title: "7 Structured Input Types",
                        meta: "text · select · rating · date",
                        body: "Supports `text`, `textarea`, `number`, `select`, `checkbox`, `date`, and `rating` (1–5) with per-field required checks.",
                    },
                    {
                        label: "SHEET SYNC",
                        title: "Automatic Row Append",
                        meta: "ensureTargetSheet()",
                        body: "Auto-creates header columns on Row 1 and writes numeric/rating values with proper numeric coercion for immediate `=AVERAGE()` or pivot analysis.",
                    },
                    {
                        label: "ANALYTICS",
                        title: "Live Response Summary",
                        meta: "form.getSummary()",
                        body: "Computes total submissions, average ratings, numeric sums, and choice counts straight from the linked sheet.",
                    },
                    {
                        label: "AI & MCP",
                        title: "3 Dedicated Form MCP Tools",
                        meta: "form_configure · form_submit_response",
                        body: "Claude and Codex can scaffold intake forms, link them to sheets, and query or submit structured entries.",
                    },
                ],
            },
            {
                id: "form-sdk-code",
                heading: "Programmatic Form & submission API",
                code: {
                    title: "form-to-sheet.ts",
                    lang: "typescript",
                    body: `const form = office.form("form-csat");

form.setSpec({
  title: "Customer Feedback",
  targetSheetId: "sheet-csat",
  fields: [
    { id: "company", label: "Company", type: "text", required: true },
    { id: "score", label: "Rating", type: "rating", required: true },
  ],
});

// Appends Row 2 in sheet-csat and refreshes bound Docs/Slides
const res = form.submitResponse({ company: "Acme Corp", score: 5 });
console.log(res.rowIndex, form.getSummary().fieldStats);`,
                },
            },
        ],
    },
    ...NON_DOC_PAGES_EN,
    {
        slug: "ai/mcp",
        group: "AI Agents & MCP",
        badge: "Protocol · MCP 2025",
        title: "Claude · Codex MCP",
        description: "Expose just 5 core/discovery tools by default (--toolset compact, ~88% fewer prompt tokens) while keeping all 43+ capabilities, 4 live Resources, and 5 Prompts callable on demand.",
        sections: [
            {
                id: "mcp-architecture",
                heading: "Client topology",
                diagram: {
                    id: "mcp-topology",
                    caption: "5-Tool Progressive Disclosure (--toolset compact) reduces prompt overhead while searching and invoking all 43+ built-in and plugin tools on demand",
                },
                codeTabs: [
                    {
                        label: "Claude Code",
                        lang: "bash",
                        body: `# Write .mcp.json (defaults to --toolset compact: 5 tools exposed, ~88% token reduction)
npx @barocss/office-sdk setup --client claude --write

# Or scope to specific domains for specialized multi-agent workers
npx @barocss/office-sdk setup --client claude --toolset sheets,collab --write`,
                    },
                    {
                        label: "OpenAI Codex",
                        lang: "bash",
                        body: `# Write .codex/config.toml (compact 5-tool mode by default)
npx @barocss/office-sdk setup --client codex --write`,
                    },
                    {
                        label: "Cursor",
                        lang: "bash",
                        body: `# Write .cursor/mcp.json
npx @barocss/office-sdk setup --client cursor --write`,
                    },
                    {
                        label: "Live HTTP Server",
                        lang: "bash",
                        body: `# Run collaborative HTTP/SSE + /api/mcp?toolset=compact server
PORT=5420 npm run dev:server`,
                    },
                ],
            },
            {
                id: "mcp-progressive-disclosure",
                heading: "Progressive Disclosure: 43 → 5 Tools (--toolset)",
                paragraphs: [
                    "Injecting 43 full JSON schemas into every LLM turn burns ~4,500–6,000 context tokens and degrades tool selection. The default `--toolset compact` profile exposes **only 5 core tools** in `tools/list`: agents search capabilities via `office_discover_tools` and execute them via `office_invoke` or `office_batch`.",
                ],
                cards: [
                    {
                        label: "DEFAULT · 5 TOOLS",
                        title: "--toolset compact",
                        meta: "~88% context saved",
                        body: "Exposes only `office_discover_tools`, `office_invoke`, `office_batch`, `workspace_list`, and `office_context_pack`. Automatically indexes `office.use()` plugin tools too.",
                    },
                    {
                        label: "ROLE-SCOPED",
                        title: "--toolset sheets,collab",
                        meta: "multi-agent isolation",
                        body: "Slice `tools/list` per worker role using comma-separated domains (`docs`, `wiki`, `sheets`, `bases`, `slides`, `boards`, `forms`, `collab`, `worktree`).",
                    },
                    {
                        label: "LEGACY · ALL SCHEMAS",
                        title: "--toolset full",
                        meta: "45 schemas upfront",
                        body: "Exposes the entire tool catalog directly in `tools/list` for backwards compatibility with scripts expecting flat tool schemas.",
                    },
                ],
            },
            {
                id: "mcp-inventory",
                heading: "Full catalog: 5 Core (compact) · 43+ Capabilities · 4 Resources · 5 Prompts",
                table: {
                    headers: ["Domain", "Identifiers", "Contract"],
                    rows: [
                        ["Wiki & Search", "`wiki_graph`, `wiki_create_page`, `office_list_units`, `office_search`, `office_context_pack`", "Inspect page trees/backlinks/broken links, create wiki pages, full-text search"],
                        ["Bases Tracker", "`bases_list_records`, `bases_update_record`", "Query sheet rows as typed records and atomically update status, owner, or dates"],
                        ["Docs & Sheets", "`doc_read`, `doc_append_section`, `doc_replace_text`, `sheet_read_range`, `sheet_set_range`, `sheet_set_validation`, `office_pivot`", "Edit documents, evaluate 64 formulas, enforce validation rules, compute pivots"],
                        ["Slides & Boards", "`slide_add_table`, `slide_add_chart`, `slide_autofix`, `board_add_sticky`, `board_add_mindmap_node`, `board_connect`, `board_auto_layout`", "Add tables/charts, fix overlaps, branch mindmaps and run tidy tree layout"],
                        ["Forms", "`form_get`, `form_configure`, `form_submit_response`", "Configure intake forms, append structured responses to linked sheets, and sync bindings"],
                        ["Multi-Agent Collab", "`collab_claim_lease`, `collab_release_lease`, `collab_list_leases`, `collab_add_comment`, `collab_list_comments`, `collab_resolve_comment`, `collab_audit_log`", "2D cell/block lease claiming & release, `@agent` handoff threads, and per-agent audit log"],
                        ["Safety & Visual", "`worktree_create`, `worktree_merge`, `office_sync_bindings`, `office_lint`, `office_render_preview`, `office_list_plugins`", "Isolated draft merges, binding sync, lint diagnostics, headless SVG previews"],
                        ["MCP Resources", "`office://workspace/context`, `office://wiki/graph`, `office://bases/<id>`, `office://unit/<id>`", "Read-only resources attachable via `@` mentions in Claude and Cursor"],
                        ["MCP Prompts", "`office-weekly-report`, `office-audit-sheet`, `office-sprint-plan`, `office-wiki-organize`, `office-mindmap-roadmap`", "Built-in multi-step slash prompts exposed to MCP clients"],
                    ],
                },
            },
        ],
    },
    {
        slug: "ai/worktree",
        group: "AI Agents & MCP",
        badge: "Safety · Isolation & Lint",
        title: "AI Worktree & Lint",
        description: "Branch a workspace before AI mutations, verify formulas and layout via headless SVG, and merge atomically with 3-way conflict checks.",
        sections: [
            {
                id: "worktree-flow",
                heading: "Branch → Verify → 3-Way Merge pipeline",
                paragraphs: [
                    "Multi-file AI edits can leave a workspace half-broken if an intermediate formula fails. `OfficeWorktree` clones the workspace at a recorded revision base and commits changes back only after `lintAll()` and `renderPreview()` pass.",
                ],
                diagram: {
                    id: "sync-isolation",
                    caption: "Worktree fork, Lint/SVG verification gate, and 3-way conflict-checked atomic merge",
                },
                code: {
                    title: "worktree-merge.ts",
                    lang: "typescript",
                    body: `import { createOfficeWorktree } from "@barocss/office-sdk";

const wt = createOfficeWorktree(ws, {
  title: "Apply Q4 Actuals",
  author: "claude-agent",
});

wt.sdk.sheet("sheet-q4-rev").setCell("B2", 58_000_000);
wt.sdk.syncBindings();
wt.sdk.slide("slide-exec").autoFixLayout();

const report = wt.diff();
if (report.lint.ok) {
  // Throws WorktreeConflictError if a human edited the same cell concurrently
  wt.merge();
}`,
                },
            },
            {
                id: "headless-visual-gate",
                heading: "Browserless SVG visual feedback",
                paragraphs: [
                    "Agents call `office.renderPreview(unitId, { showLintOverlay: true })` to inspect documents, sheets, and slides as deterministic SVG snapshots without launching a headless browser. Overlapping slide objects render dashed red diagnostics so the agent can call `autoFixLayout()` before merging.",
                ],
                callout: {
                    tone: "warning",
                    title: "Default conflict policy",
                    body: "`wt.merge()` enforces optimistic 3-way conflict detection by default. Pass `{ force: true }` only for intentional batch overwrites.",
                },
            },
        ],
    },
    {
        slug: "ai/multi-agent",
        group: "AI Agents & MCP",
        badge: "Multi-Agent · v1.3.0",
        title: "Multi-Agent Editing",
        description: "Let multiple AI agents edit one document or sheet concurrently without semantic trampling — using region leases, @agent handoffs, and per-agent selective rollback.",
        sections: [
            {
                id: "multi-agent-architecture",
                heading: "Leases, handoffs & selective rollback",
                paragraphs: [
                    "CRDTs guarantee character-level convergence, but two agents rewriting the **same paragraph or cell range (`B2:B5`)** still produce corrupted prose. `office.collab` (`MultiAgentCoordinator`) adds TTL region leases, `@agent` handoff threads, and per-agent rollback on top of the shared workspace.",
                ],
                diagram: {
                    id: "multi-agent-collab",
                    caption: "Finance Analyst, Writer Agent, and Reviewer Agent coordinating on one shared workspace via office.collab",
                },
                interactive: "multi-agent-sandbox",
                cards: [
                    {
                        label: "REGION LEASES",
                        title: "2D Range & Block Overlap Checks",
                        meta: "claimLease() · scopesOverlap()",
                        body: "Detects 2D intersection between `range:B2:D5` and `range:C4:E8` or overlapping block ranges and returns structured `conflict` metadata.",
                    },
                    {
                        label: "HANDOFF THREADS",
                        title: "@agent Inline Comments",
                        meta: "addComment() · resolveComment()",
                        body: "Automatically extracts `@mentions` so downstream agents pull only open threads assigned to them via MCP `collab_list_comments`.",
                    },
                    {
                        label: "SELECTIVE ROLLBACK",
                        title: "Per-Agent Revert",
                        meta: "runAsAgent() · rollbackEdit()",
                        body: "Reverts only a single agent's cells or inserted blocks without undoing concurrent edits from humans or other agents.",
                    },
                    {
                        label: "WORKTREE AUTO-MERGE",
                        title: "Cell-Level 3-Way Sheet Merge",
                        meta: "detectConflicts()",
                        body: "Parallel Sheet Worktrees modifying disjoint cells (`B2` vs `D4`) merge cleanly; only exact same-cell collisions block.",
                    },
                ],
            },
            {
                id: "multi-agent-code",
                heading: "Multi-agent coordination example",
                code: {
                    title: "multi-agent.ts",
                    lang: "typescript",
                    body: `const office = createOffice(ws);

// 1. Finance Agent leases B2:B5 & edits (overlapping claims are rejected)
const { record } = office.collab.runAsAgent(
  { unitId: "sheet-q4", actor: "finance-agent", scope: "range:B2:B5", intent: "Apply Q4 actuals" },
  () => office.sheet("sheet-q4").setCell("B2", 56_000_000),
);

// 2. Leave an @mention handoff thread for Writer Agent
office.collab.addComment({
  unitId: "doc-q4",
  target: "section:2",
  author: "finance-agent",
  body: "@writer-agent Updated B2 actuals. Please refresh summary bindings.",
});

// 3. Selectively roll back ONLY finance-agent without touching other actors
office.collab.rollbackEdit(record.id);`,
                },
                callout: {
                    tone: "tip",
                    title: "Multi-process HTTP/SSE broadcasts & live canvas overlays",
                    body: "In Live Server mode (`apps/server`), separate agent processes share durable leases via `/api/collab/leases/claim`, `/api/collab/comments`, and `/api/collab/stream` (SSE), while the browser renders colored dashed region frames directly onto the Sheets Canvas 2D grid.",
                },
            },
        ],
    },
    {
        slug: "ai/skills",
        group: "AI Agents & MCP",
        badge: "CLI · Agent Skills",
        title: "Agent Skills",
        description: "Install the official `SKILL.md` instruction pack so agents follow BaroCSS Office formula, binding, and Worktree rules consistently.",
        sections: [
            {
                id: "install-skill",
                heading: "Client installation paths",
                codeTabs: [
                    {
                        label: "Claude Code",
                        lang: "bash",
                        body: `# Writes .claude/skills/barocss-office/SKILL.md
npx @barocss/office-sdk skill install --target claude`,
                    },
                    {
                        label: "OpenAI Codex",
                        lang: "bash",
                        body: `# Writes .codex/skills/barocss-office/SKILL.md
npx @barocss/office-sdk skill install --target codex`,
                    },
                    {
                        label: "Cursor",
                        lang: "bash",
                        body: `# Writes .cursor/skills/barocss-office/SKILL.md
npx @barocss/office-sdk skill install --target cursor`,
                    },
                    {
                        label: "Antigravity",
                        lang: "bash",
                        body: `# Writes .agents/skills/barocss-office/SKILL.md
npx @barocss/office-sdk skill install --target antigravity`,
                    },
                ],
                callout: {
                    tone: "tip",
                    title: "Inspect before installing",
                    body: "Run `npx @barocss/office-sdk skill show` to print the full `SKILL.md` contents to stdout before writing files.",
                },
            },
        ],
    },
    {
        slug: "sdk/facade",
        group: "SDK & Extensions",
        badge: "API Reference",
        title: "SDK API Reference",
        description: "Type-safe `OfficeSDK` entrypoints and domain facade contracts shared across Node.js and browser runtimes.",
        sections: [
            {
                id: "office-sdk-api",
                heading: "OfficeSDK (Entrypoint)",
                api: [
                    {
                        signature: "createOffice(workspace: Workspace)",
                        returns: "OfficeSDK",
                        summary: "Creates a unified SDK facade over an existing `Workspace` instance.",
                    },
                    {
                        signature: "office.doc(id) / sheet(id) / slide(id) / board(id) / form(id)",
                        returns: "DomainFacade",
                        summary: "Returns the high-level domain facade bound to the specified unit ID.",
                    },
                    {
                        signature: "office.collab",
                        returns: "MultiAgentCoordinator",
                        summary: "Coordinates region leases (`claimLease`), `@agent` handoff threads, `runAsAgent()`, and per-agent `rollbackEdit()`.",
                    },
                    {
                        signature: "office.syncBindings()",
                        returns: "BindingSyncReport",
                        summary: "Re-evaluates source Sheet cells and updates every `{{sheet!Cell}}` token across Docs and Slides.",
                    },
                    {
                        signature: "office.lintAll() / office.lintUnit(unitId)",
                        returns: "WorkspaceLintReport | UnitLintReport",
                        summary: "Checks formula errors (`#REF!`, `#DIV/0!`), validation violations, slide overlaps, and custom plugin rules.",
                    },
                    {
                        signature: "office.wikiGraph() / office.search(query, limit?)",
                        returns: "WikiGraphReport | SearchReport",
                        summary: "Computes wiki hierarchy/backlinks or runs cross-unit full-text search.",
                    },
                    {
                        signature: "office.use(plugin: OfficePlugin)",
                        returns: "OfficeSDK",
                        summary: "Idempotently registers custom formulas, lint rules, and domain MCP tools.",
                    },
                ],
            },
            {
                id: "range-facade-api",
                heading: "Fluent SheetRangeFacade",
                code: {
                    title: "range-facade.ts",
                    lang: "typescript",
                    body: `office
  .sheet("sheet-q4-rev")
  .range("B2:B4")
  .setNumberFormat("currency")
  .setConditionalFormat("databar")
  .setStyle({ bold: true, align: "right" });`,
                },
            },
        ],
    },
    {
        slug: "sdk/plugins",
        group: "SDK & Extensions",
        badge: "Extensibility · office.use()",
        title: "Plugin API",
        description: "Package domain spreadsheet formulas, compliance lint rules, and custom AI tools into a single `OfficePlugin`.",
        sections: [
            {
                id: "plugin-hooks",
                heading: "Three extension hooks",
                cards: [
                    {
                        label: "FORMULAS",
                        title: "Custom Sheet Functions",
                        meta: "formulas: Record<string, Fn>",
                        body: "Exposed immediately inside the safe AST formula evaluator — e.g. `=MARGIN(B2, C2)`.",
                    },
                    {
                        label: "LINT RULES",
                        title: "Compliance & Policy Checks",
                        meta: "lintRules: LintRule[]",
                        body: "Runs automatically in Worktree merge gates and editor header lint badges.",
                    },
                    {
                        label: "MCP TOOLS",
                        title: "Domain Agent Tools",
                        meta: "tools: PluginTool[]",
                        body: "Declared JSON Schema tools are surfaced automatically via MCP `tools/list`.",
                    },
                ],
            },
            {
                id: "plugin-example",
                heading: "Example plugin",
                code: {
                    title: "finance-plugin.ts",
                    lang: "typescript",
                    body: `import { createOffice } from "@barocss/office-sdk";
import type { OfficePlugin } from "@barocss/office-sdk";

const financePlugin: OfficePlugin = {
  name: "acme-finance",
  version: "1.2.0",
  formulas: {
    MARGIN: ([rev, cost]) => {
      const r = Number(rev ?? 0);
      const c = Number(cost ?? 0);
      return r ? Math.round(((r - c) / r) * 1000) / 10 : 0;
    },
  },
  lintRules: [
    ({ kind, unitId, office }) => {
      if (kind !== "doc") return [];
      if (!office.doc(unitId).readText().includes("SECRET-KEY")) return [];
      return [{
        unitId,
        kind: "doc",
        severity: "error",
        code: "ACME_SECRET_LEAK",
        message: "Sensitive key pattern detected in document.",
        location: "document",
      }];
    },
  ],
  tools: [
    {
      name: "check_margin",
      description: "Verify cell margin is at least 30%",
      inputSchema: {
        type: "object",
        properties: { sheetId: { type: "string" }, ref: { type: "string" } },
      },
      execute: (args, office) => {
        const val = Number(office.sheet(String(args.sheetId)).evaluateCell(String(args.ref)));
        return { margin: val, healthy: val >= 30 };
      },
    },
  ],
};

const office = createOffice(ws).use(financePlugin);`,
                },
            },
        ],
    },
    {
        slug: "sdk/bindings",
        group: "SDK & Extensions",
        badge: "Cross-Unit Graph",
        title: "Live Data Bindings",
        description: "Project evaluated spreadsheet cells into Docs and Slides via deterministic one-way data bindings.",
        sections: [
            {
                id: "binding-diagram",
                heading: "Projection flow",
                diagram: {
                    id: "binding-flow",
                    caption: "Sheet cell evaluation → syncBindings() → Docs inline chips and Slides KPI cards",
                },
                interactive: "binding-sandbox",
                code: {
                    title: "Binding Token Grammar",
                    lang: "text",
                    body: `# Raw syntax: {{<sheetUnitId>!<A1Ref>[:format]}}
{{sheet-q4-rev!B5:currency}}
{{sheet-q4-rev!C2:percent}}

# Serialized form after syncBindings() (retains source lineage)
{{sheet-q4-rev!B5:currency => ₩145,000,000}}`,
                },
                callout: {
                    tone: "tip",
                    title: "Drift detection & lineage",
                    body: "`office.listBindings()` reports `staleCount` whenever a source cell changes before the target document re-syncs.",
                },
            },
        ],
    },
    {
        slug: "sdk/packages",
        group: "SDK & Extensions",
        badge: "npm · v2.1.0",
        title: "Packages",
        description: "Layered dependency graph and responsibilities across all 7 published `@barocss/office-*` packages.",
        sections: [
            {
                id: "package-layers",
                heading: "Dependency layers",
                diagram: {
                    id: "package-graph",
                    caption: "Unidirectional dependency graph from schemas/core up to domain engines and the unified SDK",
                },
            },
            {
                id: "package-matrix",
                heading: "Published packages (v2.1.0)",
                table: {
                    headers: ["Package", "Version", "Scope"],
                    rows: [
                        ["`@barocss/office-sdk`", "2.1.0", "Unified Facades (**8 Apps**: Docs, Sheets, Slides, Boards, Forms, Database, Notebook, **Spec Studio Pro**), Clarification Queue, `Flow→Board`, SDD Bundle, `office.automations`, Multi-Agent Collab, 66+ tools in 5-Tool Compact MCP CLI"],
                        ["`@barocss/office-core`", "2.1.0", "`Workspace`, `DocUnit`, `SheetUnit`, CRDT `ProjectRecord` (Constitution & Non-Goals), 8-unit Local & HTTP/SSE sync adapters"],
                        ["`@barocss/office-schemas`", "2.1.0", "CRDT schemas for Docs, Sheets, Slides/Boards + native `OFFICE_FORM_SCHEMA`, `OFFICE_DATABASE_SCHEMA`, `OFFICE_NOTEBOOK_SCHEMA`, `OFFICE_SPEC_SCHEMA` (incl. `ux_spec`)"],
                        ["`@barocss/office-doc`", "2.1.0", "Block drag handles, Focus Mode, `{{` live binding picker, 2-column blocks, A4 header/footer, clipboard image paste & DOCX I/O"],
                        ["`@barocss/office-sheet`", "2.1.0", "68-function AST engine, formula autocomplete, Format Painter, Freeze Panes, Conditional Formatting, Multi-Sheet tabs, pivot & XLSX I/O"],
                        ["`@barocss/office-slide`", "2.1.0", "Slides (thumbnail DnD, Layers, master footer) & Boards (timer, dot voting, color cluster, Mermaid, Flow→Board) + PPTX I/O"],
                        ["`@barocss/office-ai-harness`", "2.1.0", "AI edit proposal preview, Worktree PR Review Inbox, LLM tool loop"],
                    ],
                },
            },
        ],
    },
];
