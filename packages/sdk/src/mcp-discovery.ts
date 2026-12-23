/**
 * Progressive Disclosure MCP Tool Discovery & Toolset Profiles
 *
 * Reduces initial `tools/list` context-window overhead by ~85-90% (from 43+ schemas
 * down to 5 core/meta tools in `compact` mode) while keeping 100% of built-in and
 * plugin capabilities discoverable and invocable on demand.
 */

export interface McpToolDefinition {
    name: string;
    description: string;
    inputSchema: Record<string, unknown>;
}

export type McpToolCategory =
    | "core"
    | "docs"
    | "wiki"
    | "sheets"
    | "bases"
    | "slides"
    | "boards"
    | "forms"
    | "database"
    | "notebook"
    | "automations"
    | "spec"
    | "workflow"
    | "flags"
    | "api"
    | "timeline"
    | "diagram"
    | "dashboard"
    | "design"
    | "issue"
    | "schedule"
    | "collab"
    | "worktree"
    | "plugins";

export interface DiscoverToolsQuery {
    query?: string;
    category?: string;
    includeSchema?: boolean;
    limit?: number;
}

export interface DiscoveredToolEntry {
    name: string;
    category: McpToolCategory;
    description: string;
    requiredArgs: string[];
    inputSchema?: Record<string, unknown>;
}

export interface DiscoverToolsResult {
    totalCatalogTools: number;
    matchedCount: number;
    categories: Record<string, number>;
    hint: string;
    tools: DiscoveredToolEntry[];
}

export const COMPACT_CORE_TOOL_NAMES = [
    "office_discover_tools",
    "office_invoke",
    "office_batch",
    "workspace_list",
    "office_context_pack",
] as const;

export const DISCOVERY_META_TOOLS: McpToolDefinition[] = [
    {
        name: "office_discover_tools",
        description:
            "Search the full BaroCSS Office tool catalog (50+ built-in tools + plugins) by keyword or category (docs, wiki, sheets, bases, slides, boards, forms, database, notebook, automations, spec, collab, worktree, core) and return matching names, descriptions, and JSON inputSchemas. Execute any returned tool with office_invoke or office_batch.",
        inputSchema: {
            type: "object",
            properties: {
                query: {
                    type: "string",
                    description:
                        "Optional search keywords (English or Korean), e.g. 'lease', 'pivot', 'mindmap', 'form', 'chart', 'wiki', 'spec', 'prd', 'rollback'. Leave empty to browse by category.",
                },
                category: {
                    type: "string",
                    description:
                        "Optional category filter: all | core | docs | wiki | sheets | bases | slides | boards | forms | database | notebook | automations | spec | collab | worktree | plugins",
                },
                includeSchema: {
                    type: "boolean",
                    description: "Include full JSON inputSchema for each match (default: true). Set false for ultra-compact listing.",
                },
                limit: {
                    type: "number",
                    description: "Maximum tools to return (default: 12, max: 60).",
                },
            },
        },
    },
    {
        name: "office_invoke",
        description:
            "Invoke any BaroCSS Office tool discovered via office_discover_tools by its exact tool name and JSON arguments object.",
        inputSchema: {
            type: "object",
            required: ["tool"],
            properties: {
                tool: {
                    type: "string",
                    description: "Exact tool name returned by office_discover_tools (e.g. 'sheet_set_range', 'collab_claim_lease', 'form_configure').",
                },
                arguments: {
                    type: "object",
                    description: "JSON arguments matching the target tool's inputSchema.",
                },
            },
        },
    },
];

const KOREAN_SYNONYMS: Record<string, string[]> = {
    문서: ["doc", "docs", "section", "markdown", "paragraph"],
    위키: ["wiki", "backlink", "graph", "page"],
    시트: ["sheet", "sheets", "cell", "range", "formula"],
    셀: ["sheet", "cell", "range"],
    수식: ["sheet", "formula", "range", "validation", "pivot"],
    피벗: ["pivot", "sheet", "group"],
    칸반: ["bases", "kanban", "timeline", "record"],
    간트: ["bases", "timeline", "gantt", "record"],
    트래커: ["bases", "record", "status"],
    슬라이드: ["slide", "slides", "deck", "kpi", "chart", "table"],
    발표: ["slide", "deck", "kpi"],
    차트: ["chart", "slide", "bar", "line", "pie"],
    표: ["table", "slide", "sheet"],
    보드: ["board", "sticky", "mindmap", "connector", "layout"],
    화이트보드: ["board", "sticky", "mindmap"],
    마인드맵: ["mindmap", "board", "layout"],
    스티커: ["sticky", "board"],
    폼: ["form", "forms", "survey", "submit", "response"],
    설문: ["form", "forms", "submit", "response"],
    응답: ["form", "response", "submit"],
    협업: ["collab", "lease", "comment", "agent", "audit"],
    에이전트: ["collab", "agent", "lease", "comment", "audit", "worktree"],
    잠금: ["lease", "claim", "release", "collab"],
    댓글: ["comment", "handoff", "mention", "resolve", "collab"],
    코멘트: ["comment", "handoff", "mention", "resolve", "collab"],
    롤백: ["audit", "collab", "worktree"],
    감사: ["audit", "lint", "collab"],
    초안: ["worktree", "draft", "merge", "diff"],
    병합: ["worktree", "merge"],
    분기: ["worktree", "create"],
    바인딩: ["binding", "bindings", "sync"],
    연동: ["binding", "sync"],
    검사: ["lint", "validation"],
    미리보기: ["preview", "render", "svg"],
    검색: ["search", "find", "context"],
    플러그인: ["plugin", "plugins"],
    데이터베이스: ["db", "database", "record", "column", "query"],
    레코드: ["db", "database", "record", "upsert", "query"],
    노트북: ["notebook", "sql", "js", "cell", "run"],
    쿼리: ["sql", "query", "notebook", "db"],
    자동화: ["automation", "automations", "trigger", "webhook", "rule"],
    트리거: ["automation", "trigger", "rule", "webhook"],
    웹훅: ["webhook", "automation", "trigger"],
    기획: ["spec", "project", "prd", "rfc", "requirement", "signoff", "decision", "lint"],
    기획서: ["spec", "project", "prd", "rfc", "requirement", "signoff", "decision", "lint"],
    스펙: ["spec", "project", "prd", "rfc", "requirement", "signoff", "decision", "lint"],
    요구사항: ["spec", "project", "prd", "rfc", "requirement", "signoff", "decision", "lint"],
    의사결정: ["spec", "project", "prd", "rfc", "requirement", "signoff", "decision", "lint"],
    승인: ["spec", "project", "prd", "rfc", "requirement", "signoff", "decision", "lint"],
    프로젝트: ["spec", "project", "prd", "rfc", "requirement", "signoff", "decision", "lint"],
    워크플로우: ["workflow", "pipeline", "node", "edge", "dag", "yaml"],
    파이프라인: ["workflow", "pipeline", "node", "edge", "dag", "yaml"],
    노드: ["workflow", "node", "edge", "board"],
    플래그: ["flags", "flag", "rollout", "targeting", "evaluate"],
    롤아웃: ["flags", "flag", "rollout", "evaluate"],
    엔드포인트: ["api", "endpoint", "openapi", "schema", "route"],
    스웨거: ["api", "openapi", "endpoint", "schema"],
    타임라인: ["timeline", "clip", "track", "marker", "srt", "video"],
    영상: ["timeline", "clip", "track", "marker", "srt", "video"],
    자막: ["timeline", "srt", "clip", "subtitle"],
    다이어그램: ["diagram", "mermaid", "architecture", "sequence", "erd"],
    아키텍처: ["diagram", "mermaid", "architecture"],
    대시보드: ["dashboard", "widget", "kpi", "chart", "metric"],
    위젯: ["dashboard", "widget", "kpi", "chart"],
    디자인: ["design", "frame", "layer", "token", "figma", "ui", "svg"],
    프레임: ["design", "frame", "layer"],
    이슈: ["issue", "kanban", "sprint", "backlog", "bug", "ticket"],
    스프린트: ["issue", "sprint", "kanban", "backlog"],
    백로그: ["issue", "backlog", "sprint"],
    일정: ["schedule", "calendar", "gantt", "milestone", "ics"],
    일정표: ["schedule", "calendar", "gantt", "milestone", "ics"],
    캘린더: ["schedule", "calendar", "event", "ics"],
};

export function classifyMcpTool(name: string): McpToolCategory {
    if (name === "office_discover_tools" || name === "office_invoke") return "core";
    if (name.startsWith("collab_")) return "collab";
    if (name.startsWith("worktree_")) return "worktree";
    if (name.startsWith("wiki_")) return "wiki";
    if (name.startsWith("bases_")) return "bases";
    if (name.startsWith("form_")) return "forms";
    if (name.startsWith("db_")) return "database";
    if (name.startsWith("notebook_")) return "notebook";
    if (name.startsWith("automation_")) return "automations";
    if (name.startsWith("spec_") || name.startsWith("project_")) return "spec";
    if (name.startsWith("workflow_")) return "workflow";
    if (name.startsWith("flags_")) return "flags";
    if (name.startsWith("api_")) return "api";
    if (name.startsWith("timeline_")) return "timeline";
    if (name.startsWith("diagram_")) return "diagram";
    if (name.startsWith("dashboard_")) return "dashboard";
    if (name.startsWith("design_")) return "design";
    if (name.startsWith("issue_")) return "issue";
    if (name.startsWith("schedule_")) return "schedule";
    if (name.startsWith("board_")) return "boards";
    if (name.startsWith("slide_")) return "slides";
    if (name.startsWith("sheet_") || name === "office_pivot") return "sheets";
    if (name.startsWith("doc_") || name.startsWith("proposal_") || name === "unit_read_slice" || name === "unit_propose_edit") {
        return "docs";
    }
    if (
        name === "workspace_list" ||
        name === "unit_create" ||
        name.startsWith("office_")
    ) {
        return "core";
    }
    return "plugins";
}

const DOMAIN_SCOPED_ALWAYS_ALLOWED = new Set([
    "office_discover_tools",
    "office_invoke",
    "office_batch",
    "workspace_list",
]);

/**
 * Checks whether a given MCP tool is permitted under an active `toolset` profile.
 * - `undefined`, `""`, `"full"`, `"all"`, `"compact"`, and `"minimal"` permit all catalog tools
 *   (`compact`/`minimal` reduce `tools/list` schema payload while preserving full `office_invoke` capability).
 * - Domain-scoped profiles (e.g. `"sheets,collab"` or `"docs,wiki,worktree"`) restrict execution
 *   to the listed categories / explicit tool names (plus `office_discover_tools`, `office_invoke`,
 *   `office_batch`, and `workspace_list`, whose inner target tools are recursively checked).
 */
export function isMcpToolAllowedByToolset(toolName: string, toolset?: string): boolean {
    const trimmedName = toolName.trim();
    if (!trimmedName) return false;
    const mode = (toolset ?? "full").trim().toLowerCase();
    if (!mode || mode === "full" || mode === "all" || mode === "compact" || mode === "minimal") {
        return true;
    }
    if (DOMAIN_SCOPED_ALWAYS_ALLOWED.has(trimmedName)) {
        return true;
    }
    const requested = new Set(
        mode
            .split(",")
            .map(s => s.trim())
            .filter(Boolean),
    );
    const cat = classifyMcpTool(trimmedName);
    return requested.has(cat) || requested.has(trimmedName.toLowerCase());
}

function expandSearchTokens(rawQuery: string): string[] {
    const base = rawQuery
        .toLowerCase()
        .split(/[\s,/_-]+/)
        .map(s => s.trim())
        .filter(Boolean);
    const expanded = new Set<string>(base);
    for (const tok of base) {
        const mapped = KOREAN_SYNONYMS[tok];
        if (mapped) {
            for (const syn of mapped) expanded.add(syn);
        }
    }
    return [...expanded];
}

function extractRequiredArgs(schema: Record<string, unknown>): string[] {
    const req = schema.required;
    return Array.isArray(req) ? req.filter((v): v is string => typeof v === "string") : [];
}

function extractPropertyNames(schema: Record<string, unknown>): string[] {
    const props = schema.properties;
    if (!props || typeof props !== "object") return [];
    return Object.keys(props as Record<string, unknown>);
}

export function discoverMcpTools(
    catalog: McpToolDefinition[],
    params: DiscoverToolsQuery = {},
    toolset?: string,
): DiscoverToolsResult {
    // Exclude meta-tools themselves from discovery results so agents only see actionable capabilities,
    // and respect domain-scoped toolsets when provided.
    const searchable = catalog.filter(
        t =>
            t.name !== "office_discover_tools" &&
            t.name !== "office_invoke" &&
            isMcpToolAllowedByToolset(t.name, toolset),
    );

    const categories: Record<string, number> = {};
    for (const tool of searchable) {
        const cat = classifyMcpTool(tool.name);
        categories[cat] = (categories[cat] ?? 0) + 1;
    }

    const rawCategory = (params.category ?? "").trim().toLowerCase();
    const categoryFilter = rawCategory && rawCategory !== "all" ? rawCategory : undefined;
    const rawQuery = (params.query ?? "").trim();
    const tokens = rawQuery ? expandSearchTokens(rawQuery) : [];
    const includeSchema = params.includeSchema !== false;
    const limit = Math.max(1, Math.min(60, typeof params.limit === "number" && Number.isFinite(params.limit) ? Math.floor(params.limit) : 12));

    const scored: Array<{tool: McpToolDefinition; cat: McpToolCategory; score: number}> = [];

    for (const tool of searchable) {
        const cat = classifyMcpTool(tool.name);
        if (categoryFilter && cat !== categoryFilter) continue;

        if (tokens.length === 0) {
            scored.push({tool, cat, score: 1});
            continue;
        }

        const nameLower = tool.name.toLowerCase();
        const descLower = tool.description.toLowerCase();
        const propNames = extractPropertyNames(tool.inputSchema).join(" ").toLowerCase();
        let score = 0;

        for (const tok of tokens) {
            if (nameLower === tok) score += 100;
            else if (nameLower.includes(tok)) score += 40;
            if (cat === tok) score += 30;
            if (descLower.includes(tok)) score += 15;
            if (propNames.includes(tok)) score += 8;
        }

        if (score > 0) {
            scored.push({tool, cat, score});
        }
    }

    scored.sort((a, b) => b.score - a.score || a.tool.name.localeCompare(b.tool.name));

    const sliced = scored.slice(0, limit);
    return {
        totalCatalogTools: searchable.length,
        matchedCount: scored.length,
        categories,
        hint: "Call office_invoke({ tool: '<name>', arguments: { ... } }) or office_batch({ steps: [...] }) to execute any tool.",
        tools: sliced.map(({tool, cat}) => ({
            name: tool.name,
            category: cat,
            description: tool.description,
            requiredArgs: extractRequiredArgs(tool.inputSchema),
            ...(includeSchema ? {inputSchema: tool.inputSchema} : {}),
        })),
    };
}

export function resolveExposedMcpTools(catalog: McpToolDefinition[], toolset?: string): McpToolDefinition[] {
    const byName = new Map<string, McpToolDefinition>();
    for (const meta of DISCOVERY_META_TOOLS) {
        byName.set(meta.name, meta);
    }
    for (const tool of catalog) {
        if (!byName.has(tool.name)) {
            byName.set(tool.name, tool);
        }
    }

    const mode = (toolset ?? "full").trim().toLowerCase();
    if (!mode || mode === "full" || mode === "all") {
        // Full catalog + progressive discovery meta-tools
        return [...byName.values()];
    }

    if (mode === "compact" || mode === "minimal") {
        const out: McpToolDefinition[] = [];
        for (const name of COMPACT_CORE_TOOL_NAMES) {
            const found = byName.get(name);
            if (found) out.push(found);
        }
        return out;
    }

    // Domain-scoped list, e.g. "sheets,collab" or "docs,wiki,worktree"
    const requested = new Set(
        mode
            .split(",")
            .map(s => s.trim())
            .filter(Boolean),
    );
    const out: McpToolDefinition[] = [];
    const seen = new Set<string>();
    const add = (tool: McpToolDefinition | undefined) => {
        if (!tool || seen.has(tool.name)) return;
        seen.add(tool.name);
        out.push(tool);
    };

    // Always expose discovery + invoke + workspace_list in domain-scoped profiles
    add(byName.get("office_discover_tools"));
    add(byName.get("office_invoke"));
    add(byName.get("workspace_list"));

    for (const tool of catalog) {
        const cat = classifyMcpTool(tool.name);
        if (requested.has(cat) || requested.has(tool.name.toLowerCase())) {
            add(tool);
        }
    }
    return out;
}
