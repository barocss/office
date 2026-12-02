import assert from "node:assert/strict";
import fs from "node:fs";
import {createRequire} from "node:module";
import os from "node:os";
import path from "node:path";
import test from "node:test";
import {Client, Doc, StructuralSheet} from "@barocss/doc-sync";
import type {SharedMap} from "@barocss/doc-sync/data";
import {NodeHttpTransport} from "@barocss/doc-sync/node";
import {createDataHub} from "@barocss/doc-sync/server";
import type {ServerEvent} from "@barocss/doc-sync/sync";
import {OFFICE_DOC_SCHEMA, OFFICE_SHEET_SCHEMA, WORKSPACE_META_SCHEMA} from "@barocss/office-schemas";
import type {
    OfficeUnitMeta,
    TeamspaceRecord,
    UnitClassification,
    WorkspaceAuditEntry,
    WorkspaceMember,
    WorkspaceProfile,
    WorkspaceTier,
} from "@barocss/office-schemas";
import {startOfficeServer} from "../src/server.ts";
import {SqliteWorkspaceStore} from "../src/sqlite-store.ts";

const nodeRequire = createRequire(import.meta.url);

const waitFor = async (check: () => boolean, timeoutMs = 2000) => {
    const start = Date.now();
    while (!check()) {
        if (Date.now() - start > timeoutMs) throw new Error("Timed out waiting for condition");
        await new Promise(r => setTimeout(r, 15));
    }
};

interface McpRpcResponse<T = unknown> {
    jsonrpc: string;
    id: number | string | null;
    result?: {
        isError?: boolean;
        structuredContent?: T;
        content?: Array<{type: string; text: string}>;
        contents?: Array<{uri: string; mimeType: string; text: string}>;
    };
    error?: {code: number; message: string};
}

async function postMcp<T = unknown>(
    baseUrl: string,
    mcpPath: string,
    id: number,
    method: string,
    params: Record<string, unknown>,
    headers: Record<string, string> = {},
): Promise<McpRpcResponse<T>> {
    const res = await fetch(`${baseUrl}${mcpPath}`, {
        method: "POST",
        headers: {"content-type": "application/json", ...headers},
        body: JSON.stringify({jsonrpc: "2.0", id, method, params}),
    });
    assert.equal(res.status, 200);
    return (await res.json()) as McpRpcResponse<T>;
}

async function seedDocOverSync(
    serverBaseUrl: string,
    workspaceId: string,
    docId: string,
    text: string,
): Promise<void> {
    const doc = new Doc("human-author", OFFICE_DOC_SCHEMA);
    const {ops} = doc.edit([{op: "insert", at: [0, 0], content: text}]);
    const endpoint =
        workspaceId === "default"
            ? `${serverBaseUrl}/api/docs/${encodeURIComponent(docId)}/changes`
            : `${serverBaseUrl}/api/w/${encodeURIComponent(workspaceId)}/docs/${encodeURIComponent(docId)}/changes`;
    const res = await fetch(endpoint, {
        method: "POST",
        headers: {"content-type": "application/json"},
        body: JSON.stringify({actor: "human-author", seq: 1, ops}),
    });
    assert.equal(res.status, 200, `Failed to seed doc ${docId}: ${await res.text()}`);
}

async function seedSheetOverSync(
    serverBaseUrl: string,
    workspaceId: string,
    sheetId: string,
    label: string,
): Promise<void> {
    const sheet = new StructuralSheet({
        actor: "human-author",
        sheetId,
        rows: 100,
        columns: 26,
        schema: OFFICE_SHEET_SCHEMA,
    });
    const ops = [...sheet.setCell(0, 0, {value: label})];
    const endpoint =
        workspaceId === "default"
            ? `${serverBaseUrl}/api/sheets/${encodeURIComponent(sheetId)}/ops`
            : `${serverBaseUrl}/api/w/${encodeURIComponent(workspaceId)}/sheets/${encodeURIComponent(sheetId)}/ops`;
    const res = await fetch(endpoint, {
        method: "POST",
        headers: {"content-type": "application/json"},
        body: JSON.stringify({ops}),
    });
    assert.equal(res.status, 200, `Failed to seed sheet ${sheetId}: ${await res.text()}`);
}

async function setUnitClassificationOverSync(
    serverBaseUrl: string,
    workspaceId: string,
    unitId: string,
    classification: UnitClassification,
): Promise<void> {
    const syncBase = workspaceId === "default" ? serverBaseUrl : `${serverBaseUrl}/api/w/${workspaceId}`;
    // NodeHttpTransport appends `/api/docs/...`, so for tenant workspaces we connect directly to `/api/w/:id`
    // via a small custom fetch or by pointing NodeHttpTransport to base URL when default.
    // Wait: let's inspect how NodeHttpTransport constructs URLs or write directly via /api/w/:id/docs/__workspace_meta__/changes.
    if (workspaceId === "default") {
        const metaClient = new Client({
            schema: WORKSPACE_META_SCHEMA,
            actor: "admin-meta",
            transport: new NodeHttpTransport("__workspace_meta__", "admin-meta", syncBase),
        });
        metaClient.connect();
        await waitFor(() => metaClient.synchronized);
        let units = metaClient.data.root.get("units") as SharedMap | undefined;
        if (!units || typeof units !== "object" || !("set" in units)) {
            units = metaClient.data.createMap();
            metaClient.data.root.set("units", units);
        }
        const now = new Date().toISOString();
        const meta: OfficeUnitMeta = {
            id: unitId,
            kind: "doc",
            title: unitId,
            folderId: null,
            classification,
            createdAt: now,
            updatedAt: now,
            schemaVersion: "v1",
        };
        units.set(unitId, JSON.stringify(meta));
        await waitFor(() => (metaClient.sync?.pending.length ?? 0) === 0);
        metaClient.clearHistory();
        metaClient.disconnect();
        metaClient.dispose();
        return;
    }

    // For tenant workspace /api/w/:workspaceId/docs/__workspace_meta__/changes
    const tempHub = createDataHub();
    let deliver: ((event: ServerEvent) => void) | null = null;
    const localClient = new Client({
        schema: WORKSPACE_META_SCHEMA,
        actor: "admin-meta",
        transport: {
            subscribe(_since, onEvent) {
                deliver = onEvent;
                onEvent(structuredClone(tempHub.hello(0)));
                return () => {
                    deliver = null;
                };
            },
            send() {
                return new Promise<void>(() => {});
            },
            sendPresence() {},
        },
    });
    localClient.connect();
    try {
        const units = localClient.data.createMap();
        localClient.data.root.set("units", units);
        const now = new Date().toISOString();
        const meta: OfficeUnitMeta = {
            id: unitId,
            kind: "doc",
            title: unitId,
            folderId: null,
            classification,
            createdAt: now,
            updatedAt: now,
            schemaVersion: "v1",
        };
        units.set(unitId, JSON.stringify(meta));
        const pending = [...(localClient.sync?.pending ?? [])];
        for (const change of pending) {
            const postRes = await fetch(`${serverBaseUrl}/api/w/${workspaceId}/docs/__workspace_meta__/changes`, {
                method: "POST",
                headers: {"content-type": "application/json"},
                body: JSON.stringify(change),
            });
            assert.equal(postRes.status, 200, `Failed to submit __workspace_meta__ change: ${await postRes.text()}`);
            const env = tempHub.submit(structuredClone(change));
            if (env && deliver) {
                deliver({type: "change", envelope: structuredClone(env)});
            }
        }
    } finally {
        localClient.clearHistory();
        localClient.disconnect();
        localClient.dispose();
    }
}

test("SqliteWorkspaceStore upgrades legacy DBs and persists 3-tier profiles, teamspaces, orgConstitution, and audit_logs across restart", () => {
    const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "doc-office-v20-sqlite-"));
    try {
        // 1. Seed a legacy SQLite DB without tier, profile_json, or audit_logs
        const {DatabaseSync} = nodeRequire("node:sqlite") as {
            DatabaseSync: new (loc: string) => {exec(sql: string): void; close(): void};
        };
        const legacyDb = new DatabaseSync(path.join(tmpDir, "office.sqlite"));
        legacyDb.exec(`
            CREATE TABLE workspaces (
                id TEXT PRIMARY KEY,
                name TEXT NOT NULL,
                created_at TEXT NOT NULL
            );
            INSERT INTO workspaces (id, name, created_at)
            VALUES ('legacy-ws', 'Legacy Workspace', '2026-01-01T00:00:00.000Z');
        `);
        legacyDb.close();

        // 2. Open via SqliteWorkspaceStore — must migrate losslessly
        const store1 = new SqliteWorkspaceStore(tmpDir);
        try {
            const legacy = store1.getWorkspace("legacy-ws");
            assert.ok(legacy);
            assert.equal(legacy.name, "Legacy Workspace");
            assert.equal(legacy.tier, "team");
            assert.equal(legacy.profile.policy.requireWorktreeForAgents, false);
            assert.equal(legacy.profile.policy.defaultClassification, "internal");

            // Create personal, team, and company workspaces
            const personal = store1.createWorkspace("ws-personal", "My Personal Notes", {
                tier: "personal",
                description: "Solo scratchpad",
            });
            assert.equal(personal.tier, "personal");
            assert.equal(personal.profile.icon, "user");
            assert.equal(personal.profile.policy.defaultClassification, "public");
            assert.equal(personal.profile.policy.requireWorktreeForAgents, false);

            const team = store1.createWorkspace("ws-team", "Product Squad", {
                tier: "team",
                description: "Core squad space",
            });
            assert.equal(team.tier, "team");
            assert.equal(team.profile.icon, "users");
            assert.equal(team.profile.policy.requireWorktreeForAgents, false);

            const company = store1.createWorkspace("ws-company", "Acme Corp", {
                tier: "company",
                description: "Enterprise governed workspace",
                policy: {
                    orgConstitution: [
                        "All AI writes go through Worktree PRs.",
                        "Zero external sharing of restricted documents.",
                    ],
                },
            });
            assert.equal(company.tier, "company");
            assert.equal(company.profile.icon, "building");
            assert.equal(company.profile.policy.requireWorktreeForAgents, true);
            assert.equal(company.profile.policy.allowExternalShare, false);
            assert.equal(company.profile.policy.allowAgentAccessRestricted, false);
            assert.equal(company.profile.policy.enforceSpecSignoff, true);
            assert.deepEqual(company.profile.policy.orgConstitution, [
                "All AI writes go through Worktree PRs.",
                "Zero external sharing of restricted documents.",
            ]);

            const teamspaces: TeamspaceRecord[] = [
                {
                    id: "ts-sec",
                    key: "SEC",
                    name: "Security & Compliance",
                    description: "Restricted security reviews",
                    defaultRole: "viewer",
                    memberIds: ["u-alice"],
                    createdAt: "2026-06-01T00:00:00.000Z",
                },
            ];
            const members: WorkspaceMember[] = [
                {
                    id: "u-alice",
                    name: "Alice",
                    email: "alice@acme.io",
                    role: "owner",
                    kind: "human",
                    teamspaceIds: ["ts-sec"],
                    addedAt: "2026-06-01T00:00:00.000Z",
                },
            ];
            const patched = store1.updateWorkspaceProfile("ws-company", {
                teamspaces,
                members,
                description: "Updated enterprise workspace",
            });
            assert.ok(patched);
            assert.equal(patched.profile.teamspaces.length, 1);
            assert.equal(patched.profile.members.length, 1);

            store1.recordAudit({
                workspaceId: "ws-company",
                actor: "alice",
                actorKind: "human",
                action: "workspace.created",
                targetId: "ws-company",
                detail: "Created Acme Corp",
                outcome: "allowed",
            });
            store1.recordAudit({
                workspaceId: "ws-company",
                actor: "bot-1",
                actorKind: "agent",
                action: "mcp.blocked_by_policy",
                targetId: "doc-secret",
                detail: "Blocked POLICY_RESTRICTED_UNIT",
                outcome: "blocked",
            });

            // Temporary workspace with audit logs that will be deleted
            store1.createWorkspace("ws-ephemeral", "Ephemeral", {tier: "personal"});
            store1.recordAudit({
                workspaceId: "ws-ephemeral",
                actor: "alice",
                actorKind: "human",
                action: "workspace.created",
                detail: "Created ephemeral",
                outcome: "allowed",
            });
            assert.equal(store1.listAuditLogs("ws-ephemeral").length, 1);
            assert.equal(store1.deleteWorkspace("ws-ephemeral"), true);
            assert.equal(store1.listAuditLogs("ws-ephemeral").length, 0);
        } finally {
            store1.close();
        }

        // 3. Reopen the SAME SQLite database and verify everything survived restart
        const store2 = new SqliteWorkspaceStore(tmpDir);
        try {
            const p = store2.getWorkspace("ws-personal");
            const t = store2.getWorkspace("ws-team");
            const c = store2.getWorkspace("ws-company");
            assert.equal(p?.tier, "personal");
            assert.equal(t?.tier, "team");
            assert.equal(c?.tier, "company");
            assert.equal(c?.profile.description, "Updated enterprise workspace");
            assert.equal(c?.profile.teamspaces[0]?.key, "SEC");
            assert.equal(c?.profile.members[0]?.email, "alice@acme.io");
            assert.deepEqual(c?.profile.policy.orgConstitution, [
                "All AI writes go through Worktree PRs.",
                "Zero external sharing of restricted documents.",
            ]);

            const audits = store2.listAuditLogs("ws-company");
            assert.equal(audits.length, 2);
            assert.equal(audits[0].action, "mcp.blocked_by_policy");
            assert.equal(audits[0].outcome, "blocked");
            assert.equal(audits[0].targetId, "doc-secret");
            assert.equal(audits[1].action, "workspace.created");
        } finally {
            store2.close();
        }
    } finally {
        fs.rmSync(tmpDir, {recursive: true, force: true});
    }
});

test("HTTP workspace tier governance APIs and live MCP policy enforcement (company vs personal)", async () => {
    const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "doc-office-v20-http-"));
    const srv = await startOfficeServer({port: 0, storage: "sqlite", dataDir: tmpDir});

    try {
        // 1. Create Company workspace via POST /api/workspaces
        const createCompanyRes = await fetch(`${srv.url}/api/workspaces`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({
                id: "acme-corp",
                name: "Acme Enterprise",
                tier: "company",
                description: "Strict AI governance org",
            }),
        });
        assert.equal(createCompanyRes.status, 201);
        const createdCompany = (await createCompanyRes.json()) as {
            ok: boolean;
            id: string;
            tier: WorkspaceTier;
            profile: WorkspaceProfile;
        };
        assert.equal(createdCompany.id, "acme-corp");
        assert.equal(createdCompany.tier, "company");
        assert.equal(createdCompany.profile.policy.requireWorktreeForAgents, true);
        assert.equal(createdCompany.profile.policy.allowAgentAccessRestricted, false);
        assert.equal(createdCompany.profile.policy.allowExternalShare, false);

        // 2. Create Personal workspace via POST /api/workspaces
        const createPersonalRes = await fetch(`${srv.url}/api/workspaces`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({
                id: "solo-lab",
                name: "Solo Lab",
                tier: "personal",
                description: "Fast direct AI edits",
            }),
        });
        assert.equal(createPersonalRes.status, 201);
        const createdPersonal = (await createPersonalRes.json()) as {
            id: string;
            tier: WorkspaceTier;
            profile: WorkspaceProfile;
        };
        assert.equal(createdPersonal.tier, "personal");
        assert.equal(createdPersonal.profile.policy.requireWorktreeForAgents, false);

        // 3. Verify GET /api/workspaces returns full tier + profile records
        const listWsRes = await fetch(`${srv.url}/api/workspaces`);
        assert.equal(listWsRes.status, 200);
        const listWs = (await listWsRes.json()) as {
            workspaces: Array<{id: string; name: string; tier: WorkspaceTier; profile: WorkspaceProfile}>;
        };
        assert.equal(listWs.workspaces.find(w => w.id === "acme-corp")?.tier, "company");
        assert.equal(listWs.workspaces.find(w => w.id === "solo-lab")?.tier, "personal");

        // 4. PATCH /api/workspaces/:id updates teamspaces, members, policy, and writes audit entries
        const patchRes = await fetch(`${srv.url}/api/workspaces/acme-corp`, {
            method: "PATCH",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({
                description: "Updated strict governance org",
                teamspaces: [
                    {
                        id: "ts-eng",
                        key: "ENG",
                        name: "Engineering",
                        description: "Core R&D",
                        defaultRole: "editor",
                        memberIds: ["m-1"],
                        createdAt: new Date().toISOString(),
                    },
                ],
                members: [
                    {
                        id: "m-1",
                        name: "Grace",
                        role: "admin",
                        kind: "human",
                        teamspaceIds: ["ts-eng"],
                        addedAt: new Date().toISOString(),
                    },
                ],
                policy: {
                    orgConstitution: ["Never ship without Worktree PR review."],
                },
            }),
        });
        assert.equal(patchRes.status, 200);
        const patched = (await patchRes.json()) as {workspace: {profile: WorkspaceProfile}};
        assert.equal(patched.workspace.profile.teamspaces.length, 1);
        assert.equal(patched.workspace.profile.members.length, 1);
        assert.deepEqual(patched.workspace.profile.policy.orgConstitution, [
            "Never ship without Worktree PR review.",
        ]);
        // Existing company flags preserved when patching partial policy
        assert.equal(patched.workspace.profile.policy.requireWorktreeForAgents, true);
        assert.equal(patched.workspace.profile.policy.allowAgentAccessRestricted, false);

        // Seed human-authored docs in acme-corp so worktree & restricted-read tests operate on live units
        await seedDocOverSync(srv.url, "acme-corp", "doc-roadmap", "Q4 Enterprise Roadmap");
        await seedDocOverSync(srv.url, "acme-corp", "doc-board-secret", "Confidential Board M&A Strategy");

        // 5. Company workspace MCP: direct mutating calls MUST be blocked with -32004 (POLICY_WORKTREE_REQUIRED)
        const blockedDoc = await postMcp(srv.url, "/api/w/acme-corp/mcp", 1, "tools/call", {
            name: "doc_append_section",
            arguments: {unitId: "doc-roadmap", heading: "Unauthorized Direct Write", body: "Should fail"},
        });
        assert.equal(blockedDoc.error?.code, -32004);
        assert.ok(blockedDoc.error?.message.includes("POLICY_WORKTREE_REQUIRED"));

        // Direct sheet write (including wrapped via office_invoke and office_batch!) also blocked with -32004
        const blockedSheet = await postMcp(srv.url, "/api/w/acme-corp/mcp", 2, "tools/call", {
            name: "sheet_set_cell",
            arguments: {unitId: "sheet-budget", ref: "A1", value: 999},
        });
        assert.equal(blockedSheet.error?.code, -32004);
        assert.ok(blockedSheet.error?.message.includes("POLICY_WORKTREE_REQUIRED"));

        const blockedInvoke = await postMcp(srv.url, "/api/w/acme-corp/mcp", 3, "tools/call", {
            name: "office_invoke",
            arguments: {
                tool: "doc_append_section",
                arguments: {unitId: "doc-roadmap", heading: "Bypass Attempt"},
            },
        });
        assert.equal(blockedInvoke.error?.code, -32004);
        assert.ok(blockedInvoke.error?.message.includes("POLICY_WORKTREE_REQUIRED"));

        const blockedBatch = await postMcp(srv.url, "/api/w/acme-corp/mcp", 4, "tools/call", {
            name: "office_batch",
            arguments: {
                steps: [
                    {tool: "workspace_list", arguments: {}},
                    {tool: "sheet_set_range", arguments: {unitId: "sheet-budget", cells: {A1: "Sneaky"}}},
                ],
            },
        });
        assert.equal(blockedBatch.error?.code, -32004);
        assert.ok(blockedBatch.error?.message.includes("POLICY_WORKTREE_REQUIRED"));

        // 6. Company workspace MCP: worktree_create + writing inside that worktree MUST succeed!
        const wtRes = await postMcp<{worktreeId: string}>(srv.url, "/api/w/acme-corp/mcp", 5, "tools/call", {
            name: "worktree_create",
            arguments: {title: "Approved Agent PR", author: "claude-agent"},
        });
        assert.equal(wtRes.error, undefined);
        const worktreeId = wtRes.result?.structuredContent?.worktreeId;
        assert.ok(worktreeId, "Expected worktree_create to return a worktreeId");

        const wtWriteRes = await postMcp<{worktreeId: string; unitId: string}>(
            srv.url,
            "/api/w/acme-corp/mcp",
            6,
            "tools/call",
            {
                name: "doc_append_section",
                arguments: {
                    unitId: "doc-roadmap",
                    worktreeId,
                    heading: "Safe Worktree Proposal",
                    body: "Queued for human PR review",
                },
            },
        );
        assert.equal(wtWriteRes.error, undefined);
        assert.equal(wtWriteRes.result?.isError, undefined);
        assert.equal(wtWriteRes.result?.structuredContent?.worktreeId, worktreeId);

        // Merge the approved worktree via HTTP and confirm worktree.merged audit log + live update
        const mergeRes = await fetch(`${srv.url}/api/w/acme-corp/worktrees/${encodeURIComponent(worktreeId)}/merge`, {
            method: "POST",
        });
        assert.equal(mergeRes.status, 200);

        // 7. Company workspace MCP: reading a unit marked classification="restricted" MUST be blocked with -32005
        await setUnitClassificationOverSync(srv.url, "acme-corp", "doc-board-secret", "restricted");

        const blockedRead = await postMcp(srv.url, "/api/w/acme-corp/mcp", 7, "tools/call", {
            name: "unit_read_slice",
            arguments: {unitId: "doc-board-secret"},
        });
        assert.equal(blockedRead.error?.code, -32005);
        assert.ok(blockedRead.error?.message.includes("POLICY_RESTRICTED_UNIT"));

        const blockedInvokeRead = await postMcp(srv.url, "/api/w/acme-corp/mcp", 8, "tools/call", {
            name: "office_invoke",
            arguments: {
                tool: "unit_read_slice",
                arguments: {unitId: "doc-board-secret"},
            },
        });
        assert.equal(blockedInvokeRead.error?.code, -32005);
        assert.ok(blockedInvokeRead.error?.message.includes("POLICY_RESTRICTED_UNIT"));

        const blockedResourceRead = await postMcp(srv.url, "/api/w/acme-corp/mcp", 9, "resources/read", {
            uri: "office://unit/doc-board-secret",
        });
        assert.equal(blockedResourceRead.error?.code, -32005);
        assert.ok(blockedResourceRead.error?.message.includes("POLICY_RESTRICTED_UNIT"));

        // 8. Verify GET /api/w/acme-corp/audit captured workspace creation, PATCH updates, blocks, and allowed tool calls
        const auditRes = await fetch(`${srv.url}/api/w/acme-corp/audit`);
        assert.equal(auditRes.status, 200);
        const auditJson = (await auditRes.json()) as {workspaceId: string; entries: WorkspaceAuditEntry[]};
        assert.equal(auditJson.workspaceId, "acme-corp");
        assert.ok(auditJson.entries.some(e => e.action === "workspace.created"));
        assert.ok(auditJson.entries.some(e => e.action === "policy.updated"));
        assert.ok(auditJson.entries.some(e => e.action === "teamspace.updated"));
        assert.ok(auditJson.entries.some(e => e.action === "member.updated"));
        assert.ok(
            auditJson.entries.some(
                e =>
                    e.action === "mcp.blocked_by_policy" &&
                    e.outcome === "blocked" &&
                    e.detail.includes("POLICY_WORKTREE_REQUIRED"),
            ),
        );
        assert.ok(
            auditJson.entries.some(
                e =>
                    e.action === "mcp.blocked_by_policy" &&
                    e.outcome === "blocked" &&
                    e.targetId === "doc-board-secret" &&
                    e.detail.includes("POLICY_RESTRICTED_UNIT"),
            ),
        );
        assert.ok(
            auditJson.entries.some(
                e => e.action === "mcp.tool_called" && e.outcome === "allowed" && e.detail === "worktree_create",
            ),
        );
        assert.ok(auditJson.entries.some(e => e.action === "worktree.merged" && e.targetId === worktreeId));

        // Verify GET /api/audit works for default workspace too
        const defaultAuditRes = await fetch(`${srv.url}/api/audit`);
        assert.equal(defaultAuditRes.status, 200);
        const defaultAuditJson = (await defaultAuditRes.json()) as {
            workspaceId: string;
            entries: WorkspaceAuditEntry[];
        };
        assert.equal(defaultAuditJson.workspaceId, "default");
        assert.ok(Array.isArray(defaultAuditJson.entries));

        // 9. Personal workspace MCP: direct writes MUST succeed cleanly without worktree blocking
        await seedDocOverSync(srv.url, "solo-lab", "doc-journal", "Initial Personal Journal");
        await seedSheetOverSync(srv.url, "solo-lab", "sheet-expenses", "Item");

        const personalDocRes = await postMcp<{applied: boolean; unitId: string}>(
            srv.url,
            "/api/w/solo-lab/mcp",
            10,
            "tools/call",
            {
                name: "doc_append_section",
                arguments: {
                    unitId: "doc-journal",
                    heading: "Direct Personal Note",
                    body: "Allowed directly in personal tier",
                },
            },
        );
        assert.equal(personalDocRes.error, undefined);
        assert.equal(personalDocRes.result?.isError, undefined);
        assert.equal(personalDocRes.result?.structuredContent?.applied, true);

        const personalSheetRes = await postMcp<{applied: boolean; unitId: string}>(
            srv.url,
            "/api/w/solo-lab/mcp",
            11,
            "tools/call",
            {
                name: "sheet_set_range",
                arguments: {
                    unitId: "sheet-expenses",
                    cells: {A1: "Coffee", B1: 5500},
                },
            },
        );
        assert.equal(personalSheetRes.error, undefined);
        assert.equal(personalSheetRes.result?.structuredContent?.applied, true);

        const personalAuditRes = await fetch(`${srv.url}/api/w/solo-lab/audit`);
        assert.equal(personalAuditRes.status, 200);
        const personalAudit = (await personalAuditRes.json()) as {entries: WorkspaceAuditEntry[]};
        assert.ok(
            personalAudit.entries.some(
                e => e.action === "mcp.tool_called" && e.outcome === "allowed" && e.detail === "doc_append_section",
            ),
        );
        assert.ok(!personalAudit.entries.some(e => e.outcome === "blocked"));
    } finally {
        await srv.close();
        fs.rmSync(tmpDir, {recursive: true, force: true});
    }
});
