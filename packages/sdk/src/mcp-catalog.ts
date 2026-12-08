import type {McpToolDefinition} from "./mcp-discovery.js";

/**
 * Shared canonical MCP tool definitions & parity helpers used by both
 * `@barocss/office-sdk` (Stdio MCP) and the HTTP MCP server.
 */

/**
 * Canonical declarative workspace automation MCP tools shared across Stdio & HTTP MCP servers.
 */
export const AUTOMATION_MCP_TOOLS: readonly McpToolDefinition[] = [
    {
        name: "automation_list",
        description: "List workspace event automation rules and recent execution logs.",
        inputSchema: {
            type: "object",
            properties: {logLimit: {type: "number"}},
        },
    },
    {
        name: "automation_create",
        description:
            "Create a declarative workspace automation rule triggered by form.submitted, db.record_updated, sheet.cell_changed, or manual events.",
        inputSchema: {
            type: "object",
            required: ["name", "trigger", "actions"],
            properties: {
                name: {type: "string"},
                trigger: {type: "object"},
                actions: {type: "array"},
                enabled: {type: "boolean"},
            },
        },
    },
    {
        name: "automation_run",
        description: "Execute an automation rule by ruleId or emit a workspace trigger event with payload.",
        inputSchema: {
            type: "object",
            properties: {
                ruleId: {type: "string"},
                triggerKind: {type: "string"},
                payload: {type: "object"},
            },
        },
    },
];

/**
 * Tool names that intentionally differ between local Stdio MCP (direct workspace file ops)
 * and HTTP Server MCP (multi-tenant CRDT DocHub / SheetStore endpoints).
 */
export const STDIO_ONLY_LOCAL_TOOL_NAMES: ReadonlySet<string> = new Set([
    "workspace_list",
    "unit_create",
    "doc_read",
    "doc_replace_text",
    "sheet_read_range",
    "slide_autofix",
]);

export interface McpCatalogParityReport {
    stdioCount: number;
    httpCount: number;
    missingInHttp: string[];
    missingInStdio: string[];
    inSync: boolean;
}

/**
 * Computes semantic tool parity between Stdio MCP and HTTP Server MCP catalogs,
 * ignoring explicitly allowlisted transport-local tools.
 */
export function computeMcpCatalogParity(
    stdioToolNames: Iterable<string>,
    httpToolNames: Iterable<string>,
): McpCatalogParityReport {
    const stdioSet = new Set(stdioToolNames);
    const httpSet = new Set(httpToolNames);

    const missingInHttp = Array.from(stdioSet)
        .filter(name => !STDIO_ONLY_LOCAL_TOOL_NAMES.has(name) && !httpSet.has(name))
        .sort();
    const missingInStdio = Array.from(httpSet)
        .filter(name => !stdioSet.has(name))
        .sort();

    return {
        stdioCount: stdioSet.size,
        httpCount: httpSet.size,
        missingInHttp,
        missingInStdio,
        inSync: missingInHttp.length === 0,
    };
}
