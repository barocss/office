import {useState} from "react";
import type {CSSProperties, ReactNode} from "react";
import {
    Check,
    Copy,
    Download,
    Moon,
    MoreHorizontal,
    Plus,
    Share2,
    SlidersHorizontal,
    Sparkles,
    Sun,
    Trash2,
} from "lucide-react";
import {
    Badge,
    Button,
    DropdownMenu,
    IconButton,
    SegmentedControl,
    Toolbar,
    ToolbarDivider,
} from "../ui/index.tsx";
import type {DocsDiagramId, DocsInteractiveId} from "./docs-data.ts";

/**
 * Monochrome Swiss-minimal architectural SVG diagrams for technical documentation.
 * Zero gradients, crisp 1px strokes, monospace technical labels.
 */
export function DocsDiagram({id, caption}: {id: DocsDiagramId; caption?: string}) {
    return (
        <figure className="docs-diagram-card">
            <div className="docs-diagram-canvas">
                {id === "architecture" && <ArchitectureDiagram />}
                {id === "sync-isolation" && <SyncIsolationDiagram />}
                {id === "binding-flow" && <BindingFlowDiagram />}
                {id === "mcp-topology" && <McpTopologyDiagram />}
                {id === "package-graph" && <PackageGraphDiagram />}
                {id === "multi-agent-collab" && <MultiAgentDiagram />}
            </div>
            {caption && <figcaption className="docs-diagram-caption">{caption}</figcaption>}
        </figure>
    );
}

function ArchitectureDiagram() {
    return (
        <svg viewBox="0 0 720 248" width="100%" role="img" aria-label="Workspace and Unit Architecture">
            <defs>
                <marker id="doc-arr" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="6" markerHeight="6" orient="auto-start-reverse">
                    <path d="M 1 1.5 L 8.5 5 L 1 8.5" fill="none" stroke="#52525b" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
                </marker>
            </defs>

            {/* Outer Workspace container */}
            <rect x="12" y="12" width="696" height="156" rx="8" fill="#ffffff" stroke="#d4d4d8" strokeWidth="1.25" strokeDasharray="4 3" />
            <text x="26" y="32" fontSize="11" fontWeight="700" fill="#09090b" fontFamily="ui-monospace, Menlo, monospace">
                WORKSPACE (single CRDT namespace · actor-scoped undo)
            </text>

            {/* 5 Unit Cards */}
            {[
                {x: 24, title: "DocUnit", sub: "Docs · Wiki", meta: "DOCX · Backlinks"},
                {x: 160, title: "SheetUnit", sub: "1000×52 · Bases", meta: "64 Fns · XLSX"},
                {x: 296, title: "SlideUnit", sub: "Slides · Charts", meta: "Presenter · PPTX"},
                {x: 432, title: "BoardUnit", sub: "Canvas · Tree", meta: "Frames · Pen"},
                {x: 568, title: "FormUnit", sub: "Forms → Sheet", meta: "7 Fields · Sync"},
            ].map(u => (
                <g key={u.title}>
                    <rect x={u.x} y="46" width="128" height="68" rx="6" fill="#fafafa" stroke="#18181b" strokeWidth="1.25" />
                    <text x={u.x + 10} y="66" fontSize="11.5" fontWeight="700" fill="#09090b" fontFamily="Inter, sans-serif">
                        {u.title}
                    </text>
                    <text x={u.x + 10} y="82" fontSize="9.5" fill="#52525b" fontFamily="ui-monospace, Menlo, monospace">
                        {u.sub}
                    </text>
                    <text x={u.x + 10} y="100" fontSize="9.5" fill="#71717a" fontFamily="Inter, sans-serif">
                        {u.meta}
                    </text>
                </g>
            ))}

            {/* Cross-unit live binding & Multi-Agent bar */}
            <rect x="24" y="128" width="672" height="28" rx="5" fill="#f4f4f5" stroke="#d4d4d8" strokeWidth="1" />
            <text x="360" y="146" textAnchor="middle" fontSize="10.5" fontWeight="600" fill="#18181b" fontFamily="ui-monospace, Menlo, monospace">
                Cross-Unit Graph: {"{{sheet!B5}}"} bindings  ·  [[wikilinks]]  ·  Multi-Agent Leases &amp; Rollback
            </text>

            {/* Connectors to persistence / sync layer */}
            <line x1="130" y1="168" x2="130" y2="196" stroke="#52525b" strokeWidth="1.25" markerEnd="url(#doc-arr)" />
            <line x1="360" y1="168" x2="360" y2="196" stroke="#52525b" strokeWidth="1.25" markerEnd="url(#doc-arr)" />
            <line x1="590" y1="168" x2="590" y2="196" stroke="#52525b" strokeWidth="1.25" markerEnd="url(#doc-arr)" />

            {/* 3 Transport / Storage Adapters */}
            {[
                {x: 24, w: 210, title: "Browser LocalStorage", sub: "Offline-first · zero server"},
                {x: 255, w: 210, title: "HTTP/SSE Sync Server", sub: "JSONL · Presence · /api/collab"},
                {x: 486, w: 210, title: "MCP Stdio / JSON-RPC", sub: "Claude · Codex · Cursor (43 tools)"},
            ].map(t => (
                <g key={t.title}>
                    <rect x={t.x} y="198" width={t.w} height="40" rx="6" fill="#09090b" />
                    <text x={t.x + t.w / 2} y="216" textAnchor="middle" fontSize="11" fontWeight="600" fill="#ffffff" fontFamily="Inter, sans-serif">
                        {t.title}
                    </text>
                    <text x={t.x + t.w / 2} y="230" textAnchor="middle" fontSize="9.5" fill="#a1a1aa" fontFamily="ui-monospace, Menlo, monospace">
                        {t.sub}
                    </text>
                </g>
            ))}
        </svg>
    );
}

function SyncIsolationDiagram() {
    return (
        <svg viewBox="0 0 720 196" width="100%" role="img" aria-label="AI Worktree Isolation and 3-Way Merge">
            <defs>
                <marker id="iso-arr" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="6" markerHeight="6" orient="auto-start-reverse">
                    <path d="M 1 1.5 L 8.5 5 L 1 8.5" fill="none" stroke="#52525b" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
                </marker>
            </defs>

            {/* Live Workspace */}
            <rect x="16" y="64" width="144" height="68" rx="6" fill="#09090b" />
            <text x="88" y="92" textAnchor="middle" fontSize="12" fontWeight="700" fill="#ffffff" fontFamily="Inter, sans-serif">
                Live Workspace
            </text>
            <text x="88" y="110" textAnchor="middle" fontSize="10" fill="#a1a1aa" fontFamily="ui-monospace, Menlo, monospace">
                human ⌘Z intact
            </text>

            {/* Branch arrow up to Worktree */}
            <path d="M 160 84 C 192 84, 192 42, 224 42" fill="none" stroke="#52525b" strokeWidth="1.3" markerEnd="url(#iso-arr)" />
            <text x="192" y="34" textAnchor="middle" fontSize="9.5" fill="#52525b" fontFamily="ui-monospace, Menlo, monospace">
                fork()
            </text>

            {/* AI Worktree sandbox */}
            <rect x="228" y="14" width="218" height="66" rx="6" fill="#fafafa" stroke="#18181b" strokeWidth="1.3" />
            <text x="242" y="34" fontSize="11.5" fontWeight="700" fill="#09090b" fontFamily="Inter, sans-serif">
                OfficeWorktree (Isolated Draft)
            </text>
            <text x="242" y="51" fontSize="10" fill="#52525b" fontFamily="ui-monospace, Menlo, monospace">
                setCell() · syncBindings() · autoFix()
            </text>
            <text x="242" y="67" fontSize="10" fill="#71717a" fontFamily="ui-monospace, Menlo, monospace">
                baseRevision snapshot recorded
            </text>

            {/* Lint + Visual gate */}
            <line x1="446" y1="47" x2="482" y2="47" stroke="#52525b" strokeWidth="1.3" markerEnd="url(#iso-arr)" />
            <rect x="486" y="14" width="218" height="66" rx="6" fill="#ffffff" stroke="#18181b" strokeWidth="1.3" />
            <text x="500" y="34" fontSize="11.5" fontWeight="700" fill="#09090b" fontFamily="Inter, sans-serif">
                Verification Gate
            </text>
            <text x="500" y="51" fontSize="10" fill="#52525b" fontFamily="ui-monospace, Menlo, monospace">
                1. lintAll() — #REF! / overlap = 0
            </text>
            <text x="500" y="67" fontSize="10" fill="#52525b" fontFamily="ui-monospace, Menlo, monospace">
                2. renderPreview() — headless SVG
            </text>

            {/* Merge back down */}
            <path d="M 595 80 L 595 144 L 468 144" fill="none" stroke="#52525b" strokeWidth="1.3" markerEnd="url(#iso-arr)" />

            {/* 3-Way Merge box */}
            <rect x="228" y="112" width="236" height="66" rx="6" fill="#f4f4f5" stroke="#18181b" strokeWidth="1.3" />
            <text x="242" y="132" fontSize="11.5" fontWeight="700" fill="#09090b" fontFamily="Inter, sans-serif">
                3-Way Conflict Check → merge()
            </text>
            <text x="242" y="149" fontSize="10" fill="#52525b" fontFamily="ui-monospace, Menlo, monospace">
                Same cell edited by human? → Reject
            </text>
            <text x="242" y="165" fontSize="10" fill="#059669" fontFamily="ui-monospace, Menlo, monospace">
                Clean diff → Atomic commit + SSE push
            </text>

            <path d="M 228 144 C 194 144, 194 114, 162 114" fill="none" stroke="#52525b" strokeWidth="1.3" markerEnd="url(#iso-arr)" />
        </svg>
    );
}

function BindingFlowDiagram() {
    return (
        <svg viewBox="0 0 720 156" width="100%" role="img" aria-label="Cross-Unit Live Data Binding Flow">
            <defs>
                <marker id="bind-arr" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="6" markerHeight="6" orient="auto-start-reverse">
                    <path d="M 1 1.5 L 8.5 5 L 1 8.5" fill="none" stroke="#52525b" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
                </marker>
            </defs>

            <rect x="16" y="34" width="196" height="88" rx="6" fill="#fafafa" stroke="#18181b" strokeWidth="1.3" />
            <text x="30" y="56" fontSize="11" fontWeight="700" fill="#09090b" fontFamily="Inter, sans-serif">
                Source: SheetUnit
            </text>
            <text x="30" y="76" fontSize="10.5" fill="#52525b" fontFamily="ui-monospace, Menlo, monospace">
                sheet-q4-rev!B5
            </text>
            <text x="30" y="94" fontSize="10.5" fill="#18181b" fontFamily="ui-monospace, Menlo, monospace">
                =SUM(B2:B4)
            </text>
            <text x="30" y="111" fontSize="10.5" fontWeight="700" fill="#059669" fontFamily="ui-monospace, Menlo, monospace">
                → 145,000,000
            </text>

            <line x1="212" y1="78" x2="262" y2="78" stroke="#52525b" strokeWidth="1.3" markerEnd="url(#bind-arr)" />

            <rect x="266" y="46" width="170" height="64" rx="6" fill="#09090b" />
            <text x="351" y="73" textAnchor="middle" fontSize="11.5" fontWeight="700" fill="#ffffff" fontFamily="ui-monospace, Menlo, monospace">
                syncBindings()
            </text>
            <text x="351" y="92" textAnchor="middle" fontSize="9.5" fill="#a1a1aa" fontFamily="ui-monospace, Menlo, monospace">
                parse · eval · format
            </text>

            <path d="M 436 66 L 474 42" fill="none" stroke="#52525b" strokeWidth="1.3" markerEnd="url(#bind-arr)" />
            <path d="M 436 90 L 474 114" fill="none" stroke="#52525b" strokeWidth="1.3" markerEnd="url(#bind-arr)" />

            <rect x="478" y="14" width="226" height="56" rx="6" fill="#ffffff" stroke="#18181b" strokeWidth="1.25" />
            <text x="492" y="35" fontSize="11" fontWeight="700" fill="#09090b" fontFamily="Inter, sans-serif">
                Target: Docs Inline Chip
            </text>
            <text x="492" y="54" fontSize="9.5" fill="#52525b" fontFamily="ui-monospace, Menlo, monospace">
                {"{{sheet-q4!B5:currency => ₩145M}}"}
            </text>

            <rect x="478" y="86" width="226" height="56" rx="6" fill="#ffffff" stroke="#18181b" strokeWidth="1.25" />
            <text x="492" y="107" fontSize="11" fontWeight="700" fill="#09090b" fontFamily="Inter, sans-serif">
                Target: Slides KPI Text
            </text>
            <text x="492" y="126" fontSize="9.5" fill="#52525b" fontFamily="ui-monospace, Menlo, monospace">
                Q4 Total: ₩145,000,000
            </text>
        </svg>
    );
}

function McpTopologyDiagram() {
    return (
        <svg viewBox="0 0 720 184" width="100%" role="img" aria-label="MCP Client to OfficeSDK Topology">
            <defs>
                <marker id="mcp-arr" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="6" markerHeight="6" orient="auto-start-reverse">
                    <path d="M 1 1.5 L 8.5 5 L 1 8.5" fill="none" stroke="#52525b" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
                </marker>
            </defs>

            {/* Left Clients */}
            {[
                {y: 16, name: "Claude Code / Desktop", cfg: ".mcp.json"},
                {y: 70, name: "OpenAI Codex CLI", cfg: ".codex/config.toml"},
                {y: 124, name: "Cursor / Custom Agent", cfg: ".cursor/mcp.json"},
            ].map(c => (
                <g key={c.name}>
                    <rect x="16" y={c.y} width="182" height="44" rx="6" fill="#fafafa" stroke="#18181b" strokeWidth="1.2" />
                    <text x="28" y={c.y + 19} fontSize="11" fontWeight="700" fill="#09090b" fontFamily="Inter, sans-serif">
                        {c.name}
                    </text>
                    <text x="28" y={c.y + 34} fontSize="9.5" fill="#71717a" fontFamily="ui-monospace, Menlo, monospace">
                        {c.cfg}
                    </text>
                    <line x1="198" y1={c.y + 22} x2="250" y2="92" stroke="#71717a" strokeWidth="1.2" markerEnd="url(#mcp-arr)" />
                </g>
            ))}

            {/* Center MCP Server */}
            <rect x="254" y="28" width="212" height="128" rx="8" fill="#09090b" />
            <text x="360" y="54" textAnchor="middle" fontSize="12" fontWeight="700" fill="#ffffff" fontFamily="ui-monospace, Menlo, monospace">
                @barocss/office-sdk mcp
            </text>
            <text x="360" y="72" textAnchor="middle" fontSize="10" fill="#a1a1aa" fontFamily="ui-monospace, Menlo, monospace">
                Stdio (JSON-RPC) or /api/mcp
            </text>
            <rect x="266" y="84" width="188" height="20" rx="4" fill="#18181b" stroke="#3f3f46" />
            <text x="360" y="98" textAnchor="middle" fontSize="9.5" fill="#e4e4e7" fontFamily="ui-monospace, Menlo, monospace">
                5 Core (compact) → 43+ Catalog
            </text>
            <rect x="266" y="109" width="188" height="20" rx="4" fill="#18181b" stroke="#3f3f46" />
            <text x="360" y="123" textAnchor="middle" fontSize="9.5" fill="#e4e4e7" fontFamily="ui-monospace, Menlo, monospace">
                --toolset compact | full | domains
            </text>

            {/* Right Storage / Live Server */}
            <line x1="466" y1="68" x2="516" y2="54" stroke="#52525b" strokeWidth="1.25" markerEnd="url(#mcp-arr)" />
            <line x1="466" y1="116" x2="516" y2="130" stroke="#52525b" strokeWidth="1.25" markerEnd="url(#mcp-arr)" />

            <rect x="520" y="22" width="184" height="58" rx="6" fill="#ffffff" stroke="#18181b" strokeWidth="1.25" />
            <text x="534" y="45" fontSize="11" fontWeight="700" fill="#09090b" fontFamily="Inter, sans-serif">
                Local Workspace File
            </text>
            <text x="534" y="63" fontSize="10" fill="#52525b" fontFamily="ui-monospace, Menlo, monospace">
                --file ./workspace.json
            </text>

            <rect x="520" y="104" width="184" height="58" rx="6" fill="#ffffff" stroke="#18181b" strokeWidth="1.25" />
            <text x="534" y="127" fontSize="11" fontWeight="700" fill="#09090b" fontFamily="Inter, sans-serif">
                Live Collaborative Server
            </text>
            <text x="534" y="145" fontSize="10" fill="#52525b" fontFamily="ui-monospace, Menlo, monospace">
                HTTP/SSE → Browser Tabs
            </text>
        </svg>
    );
}

function PackageGraphDiagram() {
    return (
        <svg viewBox="0 0 720 198" width="100%" role="img" aria-label="BaroCSS Office Layered Package Architecture">
            {/* Layer 3: SDK */}
            <rect x="16" y="12" width="688" height="44" rx="6" fill="#09090b" />
            <text x="360" y="31" textAnchor="middle" fontSize="12" fontWeight="700" fill="#ffffff" fontFamily="ui-monospace, Menlo, monospace">
                @barocss/office-sdk
            </text>
            <text x="360" y="46" textAnchor="middle" fontSize="10" fill="#a1a1aa" fontFamily="Inter, sans-serif">
                5-App Facades · Multi-Agent Collab · Worktree · Live Bindings · 43-Tool MCP CLI
            </text>

            {/* Layer 2: Domain Packages */}
            {[
                {x: 16, name: "office-doc", desc: "A4 · Wiki · DOCX"},
                {x: 192, name: "office-sheet", desc: "64 Fns · XLSX"},
                {x: 368, name: "office-slide", desc: "Charts · PPTX"},
                {x: 544, name: "office-ai-harness", desc: "Proposals · Tools"},
            ].map(p => (
                <g key={p.name}>
                    <rect x={p.x} y="74" width="160" height="46" rx="6" fill="#fafafa" stroke="#18181b" strokeWidth="1.2" />
                    <text x={p.x + 80} y="94" textAnchor="middle" fontSize="10.5" fontWeight="700" fill="#09090b" fontFamily="ui-monospace, Menlo, monospace">
                        @barocss/{p.name}
                    </text>
                    <text x={p.x + 80} y="110" textAnchor="middle" fontSize="10" fill="#52525b" fontFamily="Inter, sans-serif">
                        {p.desc}
                    </text>
                </g>
            ))}

            {/* Layer 1: Core & Schemas */}
            <rect x="16" y="138" width="336" height="46" rx="6" fill="#f4f4f5" stroke="#a1a1aa" strokeWidth="1.2" />
            <text x="184" y="158" textAnchor="middle" fontSize="11" fontWeight="700" fill="#09090b" fontFamily="ui-monospace, Menlo, monospace">
                @barocss/office-core
            </text>
            <text x="184" y="174" textAnchor="middle" fontSize="10" fill="#52525b" fontFamily="Inter, sans-serif">
                Workspace · DocUnit · SheetUnit · Local &amp; HTTP/SSE Sync
            </text>

            <rect x="368" y="138" width="336" height="46" rx="6" fill="#f4f4f5" stroke="#a1a1aa" strokeWidth="1.2" />
            <text x="536" y="158" textAnchor="middle" fontSize="11" fontWeight="700" fill="#09090b" fontFamily="ui-monospace, Menlo, monospace">
                @barocss/office-schemas
            </text>
            <text x="536" y="174" textAnchor="middle" fontSize="10" fill="#52525b" fontFamily="Inter, sans-serif">
                Deterministic Doc · Sheet · Slide · Board CRDT Schemas
            </text>
        </svg>
    );
}

function MultiAgentDiagram() {
    return (
        <svg viewBox="0 0 720 206" width="100%" role="img" aria-label="Multi-Agent Collaborative Editing Architecture">
            <defs>
                <marker id="ma-arr" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="6" markerHeight="6" orient="auto-start-reverse">
                    <path d="M 1 1.5 L 8.5 5 L 1 8.5" fill="none" stroke="#52525b" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
                </marker>
            </defs>

            {/* 3 Parallel Agents */}
            {[
                {y: 16, name: "Finance Analyst", scope: "lease: range:B2:B5", color: "#059669"},
                {y: 78, name: "Writer Agent", scope: "lease: section:2", color: "#2563eb"},
                {y: 140, name: "Reviewer Agent", scope: "lint + @handoff", color: "#7c3aed"},
            ].map(a => (
                <g key={a.name}>
                    <rect x="16" y={a.y} width="178" height="48" rx="6" fill="#fafafa" stroke="#18181b" strokeWidth="1.2" />
                    <circle cx="30" cy={a.y + 18} r="4" fill={a.color} />
                    <text x="40" y={a.y + 22} fontSize="11" fontWeight="700" fill="#09090b" fontFamily="Inter, sans-serif">
                        {a.name}
                    </text>
                    <text x="28" y={a.y + 38} fontSize="9.5" fill="#52525b" fontFamily="ui-monospace, Menlo, monospace">
                        {a.scope}
                    </text>
                    <line x1="194" y1={a.y + 24} x2="250" y2="103" stroke="#71717a" strokeWidth="1.2" markerEnd="url(#ma-arr)" />
                </g>
            ))}

            {/* Coordination Gate */}
            <rect x="254" y="24" width="212" height="158" rx="8" fill="#09090b" />
            <text x="360" y="50" textAnchor="middle" fontSize="11.5" fontWeight="700" fill="#ffffff" fontFamily="ui-monospace, Menlo, monospace">
                office.collab
            </text>
            <text x="360" y="67" textAnchor="middle" fontSize="9.5" fill="#a1a1aa" fontFamily="ui-monospace, Menlo, monospace">
                MultiAgentCoordinator
            </text>
            {[
                {y: 80, label: "1. Region Leases (2D overlap)"},
                {y: 108, label: "2. @agent Handoff Threads"},
                {y: 136, label: "3. Per-Agent Selective Rollback"},
            ].map(row => (
                <g key={row.label}>
                    <rect x="268" y={row.y} width="184" height="22" rx="4" fill="#18181b" stroke="#3f3f46" />
                    <text x="360" y={row.y + 14.5} textAnchor="middle" fontSize="9.5" fill="#e4e4e7" fontFamily="ui-monospace, Menlo, monospace">
                        {row.label}
                    </text>
                </g>
            ))}

            {/* Right: Single Shared Document */}
            <line x1="466" y1="103" x2="516" y2="103" stroke="#52525b" strokeWidth="1.3" markerEnd="url(#ma-arr)" />
            <rect x="520" y="24" width="184" height="158" rx="8" fill="#ffffff" stroke="#18181b" strokeWidth="1.3" />
            <text x="534" y="46" fontSize="11.5" fontWeight="700" fill="#09090b" fontFamily="Inter, sans-serif">
                Shared CRDT Workspace
            </text>
            <rect x="534" y="58" width="156" height="30" rx="4" fill="#ecfdf5" stroke="#a7f3d0" />
            <text x="542" y="77" fontSize="9.5" fontWeight="600" fill="#047857" fontFamily="ui-monospace, Menlo, monospace">
                B2:B5 → ₩153M (Analyst)
            </text>
            <rect x="534" y="96" width="156" height="30" rx="4" fill="#eff6ff" stroke="#bfdbfe" />
            <text x="542" y="115" fontSize="9.5" fontWeight="600" fill="#1d4ed8" fontFamily="ui-monospace, Menlo, monospace">
                sec:2 → synced (Writer)
            </text>
            <rect x="534" y="134" width="156" height="32" rx="4" fill="#f4f4f5" stroke="#d4d4d8" />
            <text x="542" y="154" fontSize="9.5" fontWeight="600" fill="#18181b" fontFamily="ui-monospace, Menlo, monospace">
                Human ⌘Z &amp; Rollback safe
            </text>
        </svg>
    );
}

/**
 * Lightweight inline technical text renderer:
 * - `code` -> <code className="docs-inline-code">
 * - **bold** -> <strong>
 * - [kbd:Key] -> <kbd className="docs-kbd">
 */
export function renderRichText(text: string): ReactNode {
    const tokens = text.split(/(`[^`]+`|\*\*[^*]+\*\*|\[kbd:[^\]]+\])/g);
    return tokens.map((tok, i) => {
        if (tok.startsWith("`") && tok.endsWith("`") && tok.length > 2) {
            return (
                <code key={i} className="docs-inline-code">
                    {tok.slice(1, -1)}
                </code>
            );
        }
        if (tok.startsWith("**") && tok.endsWith("**") && tok.length > 4) {
            return <strong key={i}>{tok.slice(2, -2)}</strong>;
        }
        if (tok.startsWith("[kbd:") && tok.endsWith("]")) {
            return (
                <kbd key={i} className="docs-kbd">
                    {tok.slice(5, -1)}
                </kbd>
            );
        }
        return tok;
    });
}

const TS_KEYWORDS = new Set([
    "import",
    "export",
    "from",
    "const",
    "let",
    "var",
    "type",
    "interface",
    "return",
    "if",
    "else",
    "await",
    "async",
    "new",
    "true",
    "false",
    "null",
    "undefined",
]);

/**
 * Zero-dependency editorial syntax highlighter for TypeScript, Bash, JSON, and Binding snippets.
 */
export function renderHighlightedCode(code: string, lang: string): ReactNode {
    const lines = code.split("\n");
    return lines.map((line, lineIdx) => {
        const trimmed = line.trimStart();
        const isComment =
            (lang === "bash" || lang === "text")
                ? trimmed.startsWith("#")
                : trimmed.startsWith("//");

        if (isComment) {
            return (
                <span key={lineIdx} className="tok-line">
                    <span className="tok-comment">{line}</span>
                    {lineIdx < lines.length - 1 ? "\n" : ""}
                </span>
            );
        }

        if (lang === "bash") {
            const parts = line.split(/(\s--[a-zA-Z0-9-]+|"[^"]*"|'[^']*')/g);
            return (
                <span key={lineIdx} className="tok-line">
                    {parts.map((p, i) => {
                        if (i === 0 && /^(npx|npm|docker|claude|curl)\b/.test(p.trim())) {
                            const m = /^(\s*)(\S+)(.*)$/.exec(p);
                            if (m) {
                                return (
                                    <span key={i}>
                                        {m[1]}
                                        <span className="tok-kw">{m[2]}</span>
                                        {m[3]}
                                    </span>
                                );
                            }
                        }
                        if (p.trimStart().startsWith("--")) return <span key={i} className="tok-flag">{p}</span>;
                        if (p.startsWith('"') || p.startsWith("'")) return <span key={i} className="tok-str">{p}</span>;
                        return <span key={i}>{p}</span>;
                    })}
                    {lineIdx < lines.length - 1 ? "\n" : ""}
                </span>
            );
        }

        // TypeScript / JSON / Binding token pass
        const commentIdx = lang === "typescript" ? line.search(/(^|\s)\/\//) : -1;
        const codePart = commentIdx >= 0 ? line.slice(0, commentIdx) : line;
        const commentPart = commentIdx >= 0 ? line.slice(commentIdx) : "";
        const parts = codePart.split(/(\{\{[^}]+\}\}|"[^"]*"|'[^']*'|`[^`]*`|\b[0-9][0-9_.]*\b|\b[A-Za-z_][A-Za-z0-9_]*\b)/g);

        return (
            <span key={lineIdx} className="tok-line">
                {parts.map((p, i) => {
                    if (!p) return null;
                    if (p.startsWith("{{") && p.endsWith("}}")) return <span key={i} className="tok-flag">{p}</span>;
                    if (p.startsWith('"') || p.startsWith("'") || p.startsWith("`")) return <span key={i} className="tok-str">{p}</span>;
                    if (/^[0-9][0-9_.]*$/.test(p)) return <span key={i} className="tok-num">{p}</span>;
                    if (TS_KEYWORDS.has(p)) return <span key={i} className="tok-kw">{p}</span>;
                    if (/^[A-Z][A-Za-z0-9_]+$/.test(p)) return <span key={i} className="tok-type">{p}</span>;
                    return <span key={i}>{p}</span>;
                })}
                {commentPart && <span className="tok-comment">{commentPart}</span>}
                {lineIdx < lines.length - 1 ? "\n" : ""}
            </span>
        );
    });
}

const UNIT_SCHEMAS: Record<
    "doc" | "sheet" | "slide" | "board",
    {label: string; pkg: string; snippet: string; wire: string}
> = {
    doc: {
        label: "DocUnit",
        pkg: "@barocss/office-doc",
        snippet: `office.doc("doc-q4").appendSection({
  heading: "Q4 요약",
  body: "총 매출: {{sheet-q4!B5:currency}}",
});`,
        wire: `{
  "unitId": "doc-q4",
  "kind": "doc",
  "revision": 14,
  "blocks": [
    { "type": "heading2", "runs": [{ "text": "Q4 요약" }] },
    { "type": "paragraph", "runs": [{ "text": "총 매출: {{sheet-q4!B5:currency => ₩145,000,000}}" }] }
  ]
}`,
    },
    sheet: {
        label: "SheetUnit",
        pkg: "@barocss/office-sheet",
        snippet: `office.sheet("sheet-q4").setCell("B5", "=SUM(B2:B4)", {
  numberFormat: "currency",
  border: "top-bottom",
});`,
        wire: `{
  "unitId": "sheet-q4",
  "kind": "sheet",
  "grid": { "rows": 1000, "cols": 52 },
  "cells": {
    "4:1": { "formula": "=SUM(B2:B4)", "evaluated": 145000000, "numberFormat": "currency", "border": "top-bottom" }
  }
}`,
    },
    slide: {
        label: "SlideUnit",
        pkg: "@barocss/office-slide",
        snippet: `office.slide("slide-exec").addChart(0, {
  kind: "bar",
  title: "Q4 Revenue",
  series: [{ label: "Docs", value: 48 }, { label: "Sync", value: 62 }],
});`,
        wire: `{
  "unitId": "slide-exec",
  "kind": "slide",
  "theme": "clean-paper",
  "slides": [
    { "id": "s-1", "notes": "Q4 핵심 실적 발표", "objects": [{ "type": "chart", "kind": "bar", "x": 80, "y": 140 }] }
  ]
}`,
    },
    board: {
        label: "BoardUnit",
        pkg: "@barocss/office-slide",
        snippet: `const board = office.board("board-q4");
const root = board.addMindmapNode({ label: "2026 Roadmap" });
board.addMindmapNode({ label: "MCP Tools", parentId: root.id });
board.autoLayout();`,
        wire: `{
  "unitId": "board-q4",
  "kind": "doc",
  "mode": "board",
  "nodes": [
    { "id": "n-1", "shape": "mindmap", "label": "2026 Roadmap", "x": 120, "y": 180 },
    { "id": "n-2", "shape": "mindmap", "label": "MCP Tools", "x": 380, "y": 180 }
  ],
  "edges": [{ "from": "n-1", "to": "n-2", "style": "curved" }]
}`,
    },
};

function UnitInspectorWidget() {
    const [kind, setKind] = useState<"doc" | "sheet" | "slide" | "board">("doc");
    const active = UNIT_SCHEMAS[kind];

    return (
        <div className="docs-widget">
            <div className="docs-widget-bar">
                <div className="docs-widget-tabs" role="tablist">
                    {(["doc", "sheet", "slide", "board"] as const).map(k => (
                        <button
                            key={k}
                            type="button"
                            role="tab"
                            aria-selected={kind === k}
                            className={`docs-widget-tab ${kind === k ? "active" : ""}`}
                            onClick={() => setKind(k)}
                        >
                            {UNIT_SCHEMAS[k].label}
                        </button>
                    ))}
                </div>
                <code className="docs-widget-pkg">{active.pkg}</code>
            </div>
            <div className="docs-widget-split">
                <div className="docs-widget-pane">
                    <div className="docs-widget-pane-label">SDK Mutation</div>
                    <pre className="docs-widget-pre">
                        <code>{renderHighlightedCode(active.snippet, "typescript")}</code>
                    </pre>
                </div>
                <div className="docs-widget-pane">
                    <div className="docs-widget-pane-label">CRDT Wire Snapshot (JSON)</div>
                    <pre className="docs-widget-pre">
                        <code>{renderHighlightedCode(active.wire, "json")}</code>
                    </pre>
                </div>
            </div>
        </div>
    );
}

function BindingSandboxWidget() {
    const [b2, setB2] = useState(48_000_000);
    const [syncedTotal, setSyncedTotal] = useState(145_000_000);
    const liveTotal = b2 + 35_000_000 + 62_000_000;
    const isStale = liveTotal !== syncedTotal;

    return (
        <div className="docs-widget">
            <div className="docs-widget-bar">
                <span className="docs-widget-title">Interactive Binding State</span>
                <span className={`docs-widget-status ${isStale ? "stale" : "ok"}`}>
                    {isStale ? "staleCount: 1 (sync required)" : "staleCount: 0 (in sync)"}
                </span>
            </div>
            <div className="docs-widget-binding-body">
                <div className="docs-widget-ctrl">
                    <label htmlFor="docs-b2-slider">
                        <code>sheet-q4-rev!B2</code>
                        <strong>₩{b2.toLocaleString("ko-KR")}</strong>
                    </label>
                    <input
                        id="docs-b2-slider"
                        type="range"
                        min={30_000_000}
                        max={90_000_000}
                        step={2_000_000}
                        value={b2}
                        onChange={e => setB2(Number(e.target.value))}
                        className="site-demo-slider"
                    />
                    <div className="docs-widget-eval-row">
                        <span><code>B5 =SUM(B2:B4)</code> → <strong>₩{liveTotal.toLocaleString("ko-KR")}</strong></span>
                        <button
                            type="button"
                            className={`site-btn-primary docs-widget-sync-btn ${isStale ? "" : "muted"}`}
                            onClick={() => setSyncedTotal(liveTotal)}
                            disabled={!isStale}
                        >
                            office.syncBindings()
                        </button>
                    </div>
                </div>
                <div className="docs-widget-token-out">
                    <div className="docs-widget-pane-label">Docs Serialized Token</div>
                    <code>{`{{sheet-q4-rev!B5:currency => ₩${syncedTotal.toLocaleString("ko-KR")}}}`}</code>
                </div>
            </div>
        </div>
    );
}

function MultiAgentSandboxWidget() {
    const [b2, setB2] = useState(48_000_000);
    const [c2, setC2] = useState("Alice");
    const [leaseHeld, setLeaseHeld] = useState(false);
    const [conflictMsg, setConflictMsg] = useState<string | null>(null);
    const [financeEdited, setFinanceEdited] = useState(false);

    const handleClaimAndEdit = () => {
        setLeaseHeld(true);
        setB2(56_000_000);
        setFinanceEdited(true);
        setConflictMsg(null);
    };

    const handleRogueAttempt = () => {
        if (leaseHeld) {
            setConflictMsg('409 Conflict: range:B2:B2 overlaps active lease "range:B2:B5" held by finance-agent');
        } else {
            setConflictMsg("No active lease held — claim finance-agent lease first to test overlap rejection.");
        }
    };

    const handleOpsDisjoint = () => {
        setC2(prev => (prev === "Alice" ? "Minji" : "Alice"));
        setConflictMsg(null);
    };

    const handleSelectiveRollback = () => {
        setB2(48_000_000);
        setFinanceEdited(false);
        setLeaseHeld(false);
        setConflictMsg(null);
    };

    return (
        <div className="docs-widget">
            <div className="docs-widget-bar">
                <span className="docs-widget-title">Interactive Multi-Agent Lease &amp; Rollback Simulator</span>
                <span className={`docs-widget-status ${leaseHeld ? "stale" : "ok"}`}>
                    {leaseHeld ? "lease: finance-agent (B2:B5)" : "leases: 0 active"}
                </span>
            </div>
            <div className="docs-widget-binding-body">
                <div style={{display: "flex", flexWrap: "wrap", gap: 6}}>
                    <button type="button" className="site-btn-primary docs-widget-sync-btn" onClick={handleClaimAndEdit}>
                        1. finance-agent: claim(B2:B5) &amp; set ₩56M
                    </button>
                    <button type="button" className="site-btn-ghost docs-widget-sync-btn" onClick={handleRogueAttempt}>
                        2. rogue-bot: claim(B2:B2)
                    </button>
                    <button type="button" className="site-btn-ghost docs-widget-sync-btn" onClick={handleOpsDisjoint}>
                        3. ops-agent: edit C2 (disjoint)
                    </button>
                    <button
                        type="button"
                        className={`site-btn-ghost docs-widget-sync-btn ${financeEdited ? "" : "muted"}`}
                        disabled={!financeEdited}
                        onClick={handleSelectiveRollback}
                    >
                        4. rollbackEdit(finance-agent)
                    </button>
                </div>

                {conflictMsg && (
                    <div
                        style={{
                            padding: "8px 11px",
                            borderRadius: 6,
                            border: "1px solid #fecaca",
                            background: "#fef2f2",
                            color: "#b91c1c",
                            fontSize: 12,
                            fontFamily: "ui-monospace, Menlo, monospace",
                        }}
                    >
                        {conflictMsg}
                    </div>
                )}

                <div className="docs-widget-token-out">
                    <div className="docs-widget-pane-label">Live Sheet Cells (C2 preserved during B2 selective rollback)</div>
                    <code>{`sheet-q4-rev!B2 = ₩${b2.toLocaleString("ko-KR")}   |   sheet-q4-rev!C2 = "${c2}"`}</code>
                </div>
            </div>
        </div>
    );
}

const DS_PREVIEW_THEME_VARS: Record<"light" | "dark", Record<string, string>> = {
    light: {
        colorScheme: "light",
        "--ds-bg-canvas": "#fafafa",
        "--ds-bg-surface": "#ffffff",
        "--ds-bg-subtle": "#f4f4f5",
        "--ds-bg-hover": "#f4f4f5",
        "--ds-bg-active": "#e4e4e7",
        "--ds-bg-elevated": "#ffffff",
        "--ds-border": "#e4e4e7",
        "--ds-border-strong": "#d4d4d8",
        "--ds-border-subtle": "#f4f4f5",
        "--ds-border-focus": "#18181b",
        "--ds-text": "#09090b",
        "--ds-text-secondary": "#3f3f46",
        "--ds-text-muted": "#71717a",
        "--ds-text-faint": "#a1a1aa",
        "--ds-primary": "#18181b",
        "--ds-primary-hover": "#27272a",
        "--ds-primary-fg": "#ffffff",
        "--ds-success": "#15803d",
        "--ds-success-dot": "#16a34a",
        "--ds-success-bg": "#f0fdf4",
        "--ds-success-border": "#bbf7d0",
        "--ds-warn": "#a16207",
        "--ds-warn-dot": "#eab308",
        "--ds-warn-bg": "#fefce8",
        "--ds-warn-border": "#fef08a",
        "--ds-danger": "#b91c1c",
        "--ds-danger-dot": "#dc2626",
        "--ds-danger-bg": "#fef2f2",
        "--ds-danger-border": "#fecaca",
        "--ds-info": "#1d4ed8",
        "--ds-info-dot": "#2563eb",
        "--ds-info-bg": "#eff6ff",
        "--ds-info-border": "#bfdbfe",
        "--ds-shadow-xs": "0 1px 2px rgba(9, 9, 11, 0.04)",
        "--ds-shadow-sm": "0 2px 6px rgba(9, 9, 11, 0.06), 0 1px 2px rgba(9, 9, 11, 0.04)",
        "--ds-shadow-popover": "0 10px 28px rgba(9, 9, 11, 0.10), 0 2px 6px rgba(9, 9, 11, 0.05)",
        "--ds-shadow-modal": "0 20px 48px rgba(9, 9, 11, 0.16), 0 4px 12px rgba(9, 9, 11, 0.06)",
    },
    dark: {
        colorScheme: "dark",
        "--ds-bg-canvas": "#09090b",
        "--ds-bg-surface": "#111113",
        "--ds-bg-subtle": "#18181b",
        "--ds-bg-hover": "#27272a",
        "--ds-bg-active": "#3f3f46",
        "--ds-bg-elevated": "#18181b",
        "--ds-border": "#27272a",
        "--ds-border-strong": "#3f3f46",
        "--ds-border-subtle": "#18181b",
        "--ds-border-focus": "#fafafa",
        "--ds-text": "#fafafa",
        "--ds-text-secondary": "#d4d4d8",
        "--ds-text-muted": "#a1a1aa",
        "--ds-text-faint": "#71717a",
        "--ds-primary": "#fafafa",
        "--ds-primary-hover": "#e4e4e7",
        "--ds-primary-fg": "#09090b",
        "--ds-success": "#4ade80",
        "--ds-success-dot": "#22c55e",
        "--ds-success-bg": "rgba(34, 197, 94, 0.14)",
        "--ds-success-border": "rgba(34, 197, 94, 0.32)",
        "--ds-warn": "#facc15",
        "--ds-warn-dot": "#eab308",
        "--ds-warn-bg": "rgba(234, 179, 8, 0.14)",
        "--ds-warn-border": "rgba(234, 179, 8, 0.32)",
        "--ds-danger": "#f87171",
        "--ds-danger-dot": "#ef4444",
        "--ds-danger-bg": "rgba(239, 68, 68, 0.14)",
        "--ds-danger-border": "rgba(239, 68, 68, 0.32)",
        "--ds-info": "#60a5fa",
        "--ds-info-dot": "#3b82f6",
        "--ds-info-bg": "rgba(59, 130, 246, 0.14)",
        "--ds-info-border": "rgba(59, 130, 246, 0.32)",
        "--ds-shadow-xs": "0 1px 2px rgba(0, 0, 0, 0.32)",
        "--ds-shadow-sm": "0 2px 8px rgba(0, 0, 0, 0.42)",
        "--ds-shadow-popover": "0 12px 32px rgba(0, 0, 0, 0.56), 0 0 0 1px rgba(255, 255, 255, 0.05)",
        "--ds-shadow-modal": "0 24px 56px rgba(0, 0, 0, 0.68), 0 0 0 1px rgba(255, 255, 255, 0.06)",
    },
};

const DS_COLOR_SWATCHES: Array<{token: string; role: string; light: string; dark: string}> = [
    {token: "--ds-bg-canvas", role: "App Canvas", light: "#fafafa", dark: "#09090b"},
    {token: "--ds-bg-surface", role: "Surface / Card", light: "#ffffff", dark: "#111113"},
    {token: "--ds-bg-subtle", role: "Subtle Fill", light: "#f4f4f5", dark: "#18181b"},
    {token: "--ds-border", role: "Default Border", light: "#e4e4e7", dark: "#27272a"},
    {token: "--ds-text", role: "Primary Ink", light: "#09090b", dark: "#fafafa"},
    {token: "--ds-primary", role: "Primary Action", light: "#18181b", dark: "#fafafa"},
    {token: "--ds-success", role: "Success Semantic", light: "#15803d", dark: "#4ade80"},
    {token: "--ds-warn", role: "Warning Semantic", light: "#a16207", dark: "#facc15"},
    {token: "--ds-danger", role: "Danger Semantic", light: "#b91c1c", dark: "#f87171"},
];

function DesignSystemLiveWidget() {
    const [previewTheme, setPreviewTheme] = useState<"light" | "dark">("light");
    const [viewMode, setViewMode] = useState<"editor" | "split" | "preview">("split");
    const [filterActive, setFilterActive] = useState(true);
    const [copiedToken, setCopiedToken] = useState<string | null>(null);
    const [lastAction, setLastAction] = useState<string>("Ready — click any primitive");

    const themeVars = DS_PREVIEW_THEME_VARS[previewTheme];

    const copyToken = (token: string) => {
        if (typeof navigator !== "undefined" && navigator.clipboard?.writeText) {
            void navigator.clipboard.writeText(`var(${token})`);
        }
        setCopiedToken(token);
        setLastAction(`Copied var(${token})`);
        window.setTimeout(() => setCopiedToken(prev => (prev === token ? null : prev)), 1400);
    };

    const sectionLabelStyle: CSSProperties = {
        fontSize: 10.5,
        fontWeight: 600,
        letterSpacing: "0.04em",
        textTransform: "uppercase",
        color: "var(--ds-text-muted)",
        marginBottom: 8,
        display: "flex",
        alignItems: "center",
        justifyContent: "space-between",
        gap: 8,
    };

    const panelStyle: CSSProperties = {
        background: "var(--ds-bg-surface)",
        border: "1px solid var(--ds-border)",
        borderRadius: "var(--ds-radius-md)",
        padding: 14,
    };

    return (
        <div
            className="docs-widget"
            data-theme={previewTheme}
            style={{
                ...(themeVars as CSSProperties),
                background: "var(--ds-bg-canvas)",
                borderColor: "var(--ds-border)",
                color: "var(--ds-text)",
                overflow: "visible",
            }}
        >
            {/* Sandbox Header Bar with Light / Dark Theme Switcher */}
            <div
                style={{
                    display: "flex",
                    alignItems: "center",
                    justifyContent: "space-between",
                    gap: 10,
                    flexWrap: "wrap",
                    padding: "10px 14px",
                    background: "var(--ds-bg-surface)",
                    borderBottom: "1px solid var(--ds-border)",
                    borderTopLeftRadius: "var(--ds-radius-md)",
                    borderTopRightRadius: "var(--ds-radius-md)",
                }}
            >
                <div style={{display: "flex", alignItems: "center", gap: 8, minWidth: 0}}>
                    <Badge tone="dark" mono>
                        DS v1
                    </Badge>
                    <span style={{fontSize: 12.5, fontWeight: 600, color: "var(--ds-text)"}}>
                        Live Token &amp; Primitives Sandbox
                    </span>
                    <Badge mono>{`data-theme="${previewTheme}"`}</Badge>
                </div>

                <SegmentedControl
                    ariaLabel="Preview theme"
                    value={previewTheme}
                    onChange={next => {
                        setPreviewTheme(next);
                        setLastAction(`Switched preview container to data-theme="${next}"`);
                    }}
                    options={[
                        {value: "light", label: "Light", icon: <Sun size={12} />},
                        {value: "dark", label: "Dark", icon: <Moon size={12} />},
                    ]}
                />
            </div>

            <div style={{padding: 14, display: "flex", flexDirection: "column", gap: 14}}>
                {/* 1. Live Color Token Swatches */}
                <div style={panelStyle}>
                    <div style={sectionLabelStyle}>
                        <span>Color Tokens (Click to copy CSS var)</span>
                        <span style={{fontFamily: "var(--ds-font-mono)", fontSize: 10.5}}>
                            {previewTheme === "light" ? "Zinc 50–950 · Light" : "Zinc 950 · Dark"}
                        </span>
                    </div>
                    <div
                        style={{
                            display: "grid",
                            gridTemplateColumns: "repeat(auto-fill, minmax(170px, 1fr))",
                            gap: 8,
                        }}
                    >
                        {DS_COLOR_SWATCHES.map(sw => {
                            const hex = previewTheme === "light" ? sw.light : sw.dark;
                            const isCopied = copiedToken === sw.token;
                            return (
                                <button
                                    key={sw.token}
                                    type="button"
                                    onClick={() => copyToken(sw.token)}
                                    style={{
                                        display: "flex",
                                        alignItems: "center",
                                        gap: 9,
                                        padding: "7px 8px",
                                        borderRadius: "var(--ds-radius-sm)",
                                        border: "1px solid var(--ds-border)",
                                        background: "var(--ds-bg-canvas)",
                                        color: "var(--ds-text)",
                                        cursor: "pointer",
                                        textAlign: "left",
                                        minWidth: 0,
                                    }}
                                    title={`Copy var(${sw.token})`}
                                >
                                    <span
                                        style={{
                                            width: 24,
                                            height: 24,
                                            borderRadius: "var(--ds-radius-xs)",
                                            background: `var(${sw.token})`,
                                            border: "1px solid var(--ds-border-strong)",
                                            flexShrink: 0,
                                        }}
                                    />
                                    <span style={{display: "flex", flexDirection: "column", gap: 1, minWidth: 0, flex: 1}}>
                                        <span
                                            style={{
                                                fontFamily: "var(--ds-font-mono)",
                                                fontSize: 10.5,
                                                fontWeight: 600,
                                                color: "var(--ds-text)",
                                                overflow: "hidden",
                                                textOverflow: "ellipsis",
                                                whiteSpace: "nowrap",
                                            }}
                                        >
                                            {sw.token}
                                        </span>
                                        <span
                                            style={{
                                                fontSize: 10.5,
                                                color: "var(--ds-text-muted)",
                                                display: "flex",
                                                alignItems: "center",
                                                justifyContent: "space-between",
                                                gap: 4,
                                            }}
                                        >
                                            <span>{sw.role}</span>
                                            <code style={{fontFamily: "var(--ds-font-mono)", fontSize: 10}}>
                                                {isCopied ? "copied" : hex}
                                            </code>
                                        </span>
                                    </span>
                                </button>
                            );
                        })}
                    </div>
                </div>

                {/* 2. Buttons & Visual Hierarchy */}
                <div style={panelStyle}>
                    <div style={sectionLabelStyle}>
                        <span>Buttons &amp; Hierarchy (1 Primary CTA Rule)</span>
                        <span style={{fontFamily: "var(--ds-font-mono)", fontSize: 10.5}}>24px · 28px · 32px</span>
                    </div>
                    <div style={{display: "flex", flexWrap: "wrap", alignItems: "center", gap: 8}}>
                        <Button
                            variant="primary"
                            icon={<Plus size={12} />}
                            onClick={() => setLastAction("Clicked Button variant='primary'")}
                        >
                            Primary
                        </Button>
                        <Button
                            variant="secondary"
                            onClick={() => setLastAction("Clicked Button variant='secondary'")}
                        >
                            Secondary
                        </Button>
                        <Button
                            variant="subtle"
                            onClick={() => setLastAction("Clicked Button variant='subtle'")}
                        >
                            Subtle
                        </Button>
                        <Button
                            variant="ghost"
                            onClick={() => setLastAction("Clicked Button variant='ghost'")}
                        >
                            Ghost
                        </Button>
                        <Button
                            variant="danger"
                            icon={<Trash2 size={12} />}
                            onClick={() => setLastAction("Clicked Button variant='danger'")}
                        >
                            Danger
                        </Button>

                        <ToolbarDivider />

                        <Button
                            variant="secondary"
                            size="xs"
                            onClick={() => setLastAction("Clicked Button size='xs' (24px)")}
                        >
                            XS 24px
                        </Button>
                        <Button
                            variant="secondary"
                            size="md"
                            onClick={() => setLastAction("Clicked Button size='md' (32px)")}
                        >
                            MD 32px
                        </Button>

                        <ToolbarDivider />

                        <IconButton
                            bordered
                            active={filterActive}
                            aria-label="Toggle filter active state"
                            title="IconButton (active toggle)"
                            onClick={() => {
                                setFilterActive(prev => !prev);
                                setLastAction(`Toggled IconButton active=${!filterActive}`);
                            }}
                        >
                            <SlidersHorizontal size={13} />
                        </IconButton>
                        <IconButton
                            bordered
                            dot="success"
                            aria-label="AI synced indicator"
                            title="IconButton with success status dot"
                            onClick={() => setLastAction("Clicked IconButton dot='success'")}
                        >
                            <Sparkles size={13} />
                        </IconButton>
                        <IconButton
                            bordered
                            dot="warn"
                            aria-label="Overflow menu indicator"
                            title="IconButton with warn status dot"
                            onClick={() => setLastAction("Clicked IconButton dot='warn'")}
                        >
                            <MoreHorizontal size={13} />
                        </IconButton>
                    </div>
                </div>

                {/* 3. Badges, SegmentedControl & DropdownMenu */}
                <div style={panelStyle}>
                    <div style={sectionLabelStyle}>
                        <span>Badges · SegmentedControl · DropdownMenu</span>
                        <span style={{fontFamily: "var(--ds-font-mono)", fontSize: 10.5}}>{lastAction}</span>
                    </div>
                    <div style={{display: "flex", flexDirection: "column", gap: 10}}>
                        <div style={{display: "flex", flexWrap: "wrap", alignItems: "center", gap: 6}}>
                            <Badge>Neutral</Badge>
                            <Badge tone="dark">Dark</Badge>
                            <Badge tone="success" dot>
                                Synced
                            </Badge>
                            <Badge tone="warn" dot>
                                2 Stale
                            </Badge>
                            <Badge tone="danger" dot>
                                Conflict
                            </Badge>
                            <Badge mono>v1.9.0</Badge>
                        </div>

                        <div style={{display: "flex", flexWrap: "wrap", alignItems: "center", justifyContent: "space-between", gap: 10}}>
                            <SegmentedControl
                                ariaLabel="Workspace pane mode"
                                value={viewMode}
                                onChange={next => {
                                    setViewMode(next);
                                    setLastAction(`SegmentedControl → "${next}"`);
                                }}
                                options={[
                                    {value: "editor", label: "Editor"},
                                    {value: "split", label: "Split", badge: 2},
                                    {value: "preview", label: "Preview", dot: "success"},
                                ]}
                            />

                            <DropdownMenu
                                align="right"
                                width={216}
                                trigger={({open, toggle}) => (
                                    <Button
                                        variant="secondary"
                                        active={open}
                                        icon={<MoreHorizontal size={13} />}
                                        onClick={toggle}
                                    >
                                        DropdownMenu
                                    </Button>
                                )}
                                items={[
                                    {type: "label", label: "View Mode"},
                                    {
                                        id: "split",
                                        label: "Split Inspector",
                                        icon: <SlidersHorizontal size={12} />,
                                        hint: "⌘\\",
                                        checked: viewMode === "split",
                                        onSelect: () => {
                                            setViewMode("split");
                                            setLastAction("DropdownMenu → Split Inspector");
                                        },
                                    },
                                    {
                                        id: "copy-link",
                                        label: "Copy Spec Link",
                                        icon: <Copy size={12} />,
                                        hint: "⇧⌘C",
                                        onSelect: () => setLastAction("DropdownMenu → Copied Spec Link"),
                                    },
                                    {
                                        id: "export",
                                        label: "Export Bundle",
                                        icon: <Download size={12} />,
                                        hint: "DOCX",
                                        onSelect: () => setLastAction("DropdownMenu → Export Bundle"),
                                    },
                                    {type: "separator"},
                                    {
                                        id: "delete",
                                        label: "Archive Draft",
                                        icon: <Trash2 size={12} />,
                                        danger: true,
                                        onSelect: () => setLastAction("DropdownMenu → Archive Draft (danger)"),
                                    },
                                ]}
                            />
                        </div>
                    </div>
                </div>

                {/* 4. Live 42px Single-Line Toolbar Specimen */}
                <div
                    style={{
                        border: "1px solid var(--ds-border)",
                        borderRadius: "var(--ds-radius-md)",
                        overflow: "visible",
                        background: "var(--ds-bg-surface)",
                    }}
                >
                    <div
                        style={{
                            padding: "7px 12px",
                            borderBottom: "1px solid var(--ds-border-subtle)",
                            background: "var(--ds-bg-subtle)",
                            borderTopLeftRadius: "var(--ds-radius-md)",
                            borderTopRightRadius: "var(--ds-radius-md)",
                            display: "flex",
                            alignItems: "center",
                            justifyContent: "space-between",
                            gap: 8,
                            flexWrap: "wrap",
                        }}
                    >
                        <span style={{fontSize: 10.5, fontWeight: 600, letterSpacing: "0.04em", textTransform: "uppercase", color: "var(--ds-text-muted)"}}>
                            42px Toolbar Specimen · Single-Line Invariant
                        </span>
                        <span style={{fontFamily: "var(--ds-font-mono)", fontSize: 10.5, color: "var(--ds-text-muted)"}}>
                            --ds-h-subbar: 42px · nowrap · 1 primary CTA
                        </span>
                    </div>

                    <Toolbar
                        style={{
                            borderBottom: "none",
                            borderBottomLeftRadius: "var(--ds-radius-md)",
                            borderBottomRightRadius: "var(--ds-radius-md)",
                        }}
                        left={
                            <>
                                <Badge mono>SPEC</Badge>
                                <span
                                    style={{
                                        fontSize: 12.5,
                                        fontWeight: 600,
                                        color: "var(--ds-text)",
                                        whiteSpace: "nowrap",
                                        overflow: "hidden",
                                        textOverflow: "ellipsis",
                                    }}
                                >
                                    Q4 Architecture Brief
                                </span>
                                <Badge tone="success" dot>
                                    Synced
                                </Badge>
                            </>
                        }
                        right={
                            <>
                                <IconButton
                                    active={filterActive}
                                    aria-label="Toggle inspector"
                                    title="Inspector"
                                    onClick={() => {
                                        setFilterActive(prev => !prev);
                                        setLastAction("Toolbar → Toggled Inspector");
                                    }}
                                >
                                    <SlidersHorizontal size={13} />
                                </IconButton>
                                <ToolbarDivider />
                                <DropdownMenu
                                    align="right"
                                    width={196}
                                    trigger={({open, toggle}) => (
                                        <IconButton
                                            active={open}
                                            aria-label="More toolbar actions"
                                            title="More actions"
                                            onClick={toggle}
                                        >
                                            <MoreHorizontal size={14} />
                                        </IconButton>
                                    )}
                                    items={[
                                        {type: "label", label: "Overflow Actions"},
                                        {
                                            id: "tb-export",
                                            label: "Export Markdown",
                                            icon: <Download size={12} />,
                                            onSelect: () => setLastAction("Toolbar Overflow → Export Markdown"),
                                        },
                                        {
                                            id: "tb-check",
                                            label: "Run Lint Gate",
                                            icon: <Check size={12} />,
                                            hint: "0 err",
                                            onSelect: () => setLastAction("Toolbar Overflow → Lint Gate Passed"),
                                        },
                                    ]}
                                />
                                <Button
                                    variant="secondary"
                                    icon={<Share2 size={12} />}
                                    onClick={() => setLastAction("Toolbar → Share")}
                                >
                                    Share
                                </Button>
                                <Button
                                    variant="primary"
                                    icon={<Plus size={12} />}
                                    onClick={() => setLastAction("Toolbar → Publish (Single Primary CTA)")}
                                >
                                    Publish
                                </Button>
                            </>
                        }
                    />
                </div>
            </div>
        </div>
    );
}

export function DocsInteractiveWidget({id}: {id: DocsInteractiveId}) {
    if (id === "unit-inspector") return <UnitInspectorWidget />;
    if (id === "binding-sandbox") return <BindingSandboxWidget />;
    if (id === "multi-agent-sandbox") return <MultiAgentSandboxWidget />;
    if (id === "design-system-live") return <DesignSystemLiveWidget />;
    return null;
}
