import type {IncomingMessage} from "node:http";

export type AuthRole = "admin" | "editor" | "viewer";

export interface ScopedAgentToken {
    token: string;
    actor: string;
    role: AuthRole;
    /** Optional MCP toolset scope (e.g. "sheets,collab" or "compact"). */
    toolset?: string;
}

export interface AuthPrincipal {
    actor: string;
    role: AuthRole;
    toolset?: string;
}

export interface ServerAuthConfig {
    apiKey?: string | null;
    agentTokens?: ScopedAgentToken[];
}

export const READ_ONLY_MCP_TOOLS = new Set([
    "office_discover_tools",
    "workspace_list",
    "unit_read_slice",
    "unit_preview_edits",
    "office_lint",
    "office_render_preview",
    "office_list_plugins",
    "office_search",
    "office_context_pack",
    "office_pivot",
    "wiki_graph",
    "bases_list_records",
    "form_get",
    "collab_list_leases",
    "collab_list_comments",
    "db_get",
    "db_query",
    "notebook_get",
    "project_list",
    "spec_get",
    "spec_lint",
    "spec_agent_bundle",
    "workflow_get",
    "flags_get",
    "flags_evaluate",
    "api_get",
    "timeline_get",
    "diagram_get",
    "dashboard_get",
    "design_get",
    "issue_get",
    "schedule_get",
    "worktree_list",
    "doc_read",
    "sheet_read_range",
    "automation_list",
]);

function isPlainRecord(val: unknown): val is Record<string, unknown> {
    return typeof val === "object" && val !== null && !Array.isArray(val);
}

/**
 * Single source of truth for deciding whether an MCP tool invocation is strictly read-only.
 * Handles argument-conditional tools (`collab_audit_log`, `spec_clarify`, `office_sync_bindings`)
 * as well as recursive wrappers (`office_invoke`, `office_batch`).
 */
export function isReadOnlyMcpToolCall(
    name: string,
    args: Record<string, unknown> = {},
    depth = 0,
): boolean {
    if (!name || depth > 5 || !isPlainRecord(args)) return false;
    if (name === "office_invoke") {
        const targetTool = String(args.tool ?? "").trim();
        if (!targetTool || targetTool === "office_invoke") return false;
        if (args.arguments !== undefined && !isPlainRecord(args.arguments)) return false;
        const targetArgs = isPlainRecord(args.arguments) ? args.arguments : {};
        return isReadOnlyMcpToolCall(targetTool, targetArgs, depth + 1);
    }
    if (name === "office_batch") {
        const steps = Array.isArray(args.steps)
            ? (args.steps as Array<{tool?: unknown; arguments?: unknown}>)
            : [];
        if (steps.length === 0 || steps.length > 20) return false;
        return steps.every(step => {
            if (!isPlainRecord(step)) return false;
            const stepTool = typeof step.tool === "string" ? step.tool.trim() : "";
            if (!stepTool || stepTool === "office_batch") return false;
            if (step.arguments !== undefined && !isPlainRecord(step.arguments)) return false;
            const stepArgs = isPlainRecord(step.arguments) ? step.arguments : {};
            return isReadOnlyMcpToolCall(stepTool, stepArgs, depth + 1);
        });
    }
    if (READ_ONLY_MCP_TOOLS.has(name)) return true;
    if (name === "collab_audit_log") {
        return !(typeof args.rollbackEditId === "string" && args.rollbackEditId.trim().length > 0);
    }
    if (name === "spec_clarify") {
        return !(typeof args.answer === "string" && args.answer.trim().length > 0);
    }
    if (name === "office_sync_bindings") {
        return args.dryRun === true;
    }
    return false;
}

/**
 * Parses `OFFICE_AGENT_TOKENS` env syntax:
 *   "tok-fin:finance-agent:editor:sheets,collab;tok-aud:auditor:viewer:compact"
 */
export function parseAgentTokensEnv(raw?: string | null): ScopedAgentToken[] {
    if (!raw || !raw.trim()) return [];
    const out: ScopedAgentToken[] = [];
    for (const entry of raw.split(";")) {
        const trimmed = entry.trim();
        if (!trimmed) continue;
        const [token, actor, roleRaw, toolset] = trimmed.split(":").map(s => s.trim());
        if (!token) continue;
        const role: AuthRole = roleRaw === "admin" || roleRaw === "viewer" ? roleRaw : "editor";
        out.push({
            token,
            actor: actor || "agent",
            role,
            ...(toolset ? {toolset} : {}),
        });
    }
    return out;
}

export class ServerAuthGuard {
    readonly enabled: boolean;
    private readonly tokens = new Map<string, AuthPrincipal>();

    constructor(config: ServerAuthConfig = {}) {
        const apiKey = config.apiKey !== undefined ? config.apiKey : process.env.OFFICE_API_KEY;
        const agentTokens =
            config.agentTokens !== undefined
                ? config.agentTokens
                : parseAgentTokensEnv(process.env.OFFICE_AGENT_TOKENS);

        if (apiKey && apiKey.trim()) {
            this.tokens.set(apiKey.trim(), {actor: "admin", role: "admin"});
        }
        for (const item of agentTokens) {
            if (item.token.trim()) {
                this.tokens.set(item.token.trim(), {
                    actor: item.actor || "agent",
                    role: item.role,
                    toolset: item.toolset,
                });
            }
        }
        this.enabled = this.tokens.size > 0;
    }

    extractToken(req: IncomingMessage, url: URL): string | null {
        const auth = req.headers.authorization;
        if (typeof auth === "string" && auth.toLowerCase().startsWith("bearer ")) {
            return auth.slice(7).trim() || null;
        }
        const xKey = req.headers["x-api-key"];
        if (typeof xKey === "string" && xKey.trim()) {
            return xKey.trim();
        }
        const qToken = url.searchParams.get("token");
        if (qToken && qToken.trim()) {
            return qToken.trim();
        }
        return null;
    }

    authenticate(req: IncomingMessage, url: URL): AuthPrincipal | null {
        if (!this.enabled) {
            return {actor: "anonymous", role: "admin"};
        }
        const token = this.extractToken(req, url);
        if (!token) return null;
        return this.tokens.get(token) ?? null;
    }

    isReadOnlyMcpCall(method: string | undefined, params: Record<string, unknown> | undefined): boolean {
        if (!method) return true;
        if (
            method === "initialize" ||
            method === "notifications/initialized" ||
            method === "tools/list" ||
            method === "resources/list" ||
            method === "resources/read" ||
            method === "prompts/list" ||
            method === "prompts/get"
        ) {
            return true;
        }
        if (method === "tools/call") {
            const name = String(params?.name ?? "");
            if (params?.arguments !== undefined && !isPlainRecord(params.arguments)) {
                return false;
            }
            const args = isPlainRecord(params?.arguments) ? params.arguments : {};
            return isReadOnlyMcpToolCall(name, args);
        }
        return false;
    }
}
