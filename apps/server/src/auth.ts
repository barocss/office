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

const READ_ONLY_MCP_TOOLS = new Set([
    "workspace_list",
    "office_context_pack",
    "office_search",
    "office_discover_tools",
    "office_lint",
    "office_render_preview",
    "office_list_plugins",
    "office_pivot",
    "unit_read_slice",
    "doc_read",
    "sheet_read_range",
    "wiki_graph",
    "bases_list_records",
    "form_get",
    "project_list",
    "spec_get",
    "spec_lint",
    "worktree_list",
    "collab_list_leases",
    "collab_list_comments",
    "collab_audit_log",
]);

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
            if (name === "office_invoke") {
                const args = (params?.arguments ?? {}) as Record<string, unknown>;
                return READ_ONLY_MCP_TOOLS.has(String(args.tool ?? ""));
            }
            return READ_ONLY_MCP_TOOLS.has(name);
        }
        return false;
    }
}
