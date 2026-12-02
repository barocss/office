import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import test from "node:test";
import {Client, Doc} from "@barocss/doc-sync";
import {createDataHub} from "@barocss/doc-sync/server";
import type {ServerEvent} from "@barocss/doc-sync/sync";
import {OFFICE_DOC_SCHEMA, WORKSPACE_META_SCHEMA} from "@barocss/office-schemas";
import type {OfficeUnitMeta, UnitClassification} from "@barocss/office-schemas";
import {parseServerCliArgs} from "../src/cli.ts";
import {startOfficeServer} from "../src/server.ts";

function extractCookiePair(res: Response): string {
    const raw = res.headers.get("set-cookie");
    assert.ok(raw, "Expected Set-Cookie header");
    const pair = raw.split(";")[0]?.trim();
    assert.ok(pair && pair.startsWith("barocss_session="), `Unexpected Set-Cookie header: ${raw}`);
    return pair;
}

async function seedDocWithCookie(
    baseUrl: string,
    workspaceId: string,
    docId: string,
    text: string,
    cookie: string,
): Promise<Response> {
    const doc = new Doc("human-author", OFFICE_DOC_SCHEMA);
    const {ops} = doc.edit([{op: "insert", at: [0, 0], content: text}]);
    return fetch(`${baseUrl}/api/w/${encodeURIComponent(workspaceId)}/docs/${encodeURIComponent(docId)}/changes`, {
        method: "POST",
        headers: {"content-type": "application/json", cookie},
        body: JSON.stringify({actor: "human-author", seq: 1, ops}),
    });
}

async function setUnitClassificationWithCookie(
    baseUrl: string,
    workspaceId: string,
    unitId: string,
    classification: UnitClassification,
    cookie: string,
): Promise<void> {
    const tempHub = createDataHub();
    let deliver: ((event: ServerEvent) => void) | null = null;
    const localClient = new Client({
        schema: WORKSPACE_META_SCHEMA,
        actor: "meta-admin",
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
            const res = await fetch(
                `${baseUrl}/api/w/${encodeURIComponent(workspaceId)}/docs/__workspace_meta__/changes`,
                {
                    method: "POST",
                    headers: {"content-type": "application/json", cookie},
                    body: JSON.stringify(change),
                },
            );
            assert.equal(res.status, 200, `Failed to set classification: ${await res.text()}`);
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

test("v2.1 self-host auth lifecycle: sessions, RBAC, invitations, DB-backed MCP tokens, and binary assets", async () => {
    const dataDir = fs.mkdtempSync(path.join(os.tmpdir(), "doc-office-v21-auth-"));
    const srv = await startOfficeServer({
        port: 0,
        storage: "sqlite",
        authMode: "accounts",
        dataDir,
    });

    try {
        // 1) Unauthenticated GET /api/auth/me -> setupRequired: true, authenticated: false; GET /api/workspaces -> 401
        const meBefore = await fetch(`${srv.url}/api/auth/me`, {
            headers: {origin: "http://localhost:5173"},
        });
        assert.equal(meBefore.status, 200);
        assert.equal(meBefore.headers.get("access-control-allow-origin"), "http://localhost:5173");
        assert.equal(meBefore.headers.get("access-control-allow-credentials"), "true");
        const meBeforeJson = (await meBefore.json()) as {
            authMode: string;
            accountsActive: boolean;
            setupRequired: boolean;
            allowSignup: boolean;
            authenticated: boolean;
            user: unknown;
            workspaces: unknown[];
        };
        assert.equal(meBeforeJson.authMode, "accounts");
        assert.equal(meBeforeJson.accountsActive, true);
        assert.equal(meBeforeJson.setupRequired, true);
        assert.equal(meBeforeJson.allowSignup, true);
        assert.equal(meBeforeJson.authenticated, false);
        assert.equal(meBeforeJson.user, null);
        assert.deepEqual(meBeforeJson.workspaces, []);

        const unauthWs = await fetch(`${srv.url}/api/workspaces`);
        assert.equal(unauthWs.status, 401);

        // 2) First user registers -> gets session cookie -> /api/auth/me -> logout -> wrong pw (401) -> right pw (200)
        const regBadPw = await fetch(`${srv.url}/api/auth/register`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({email: "alice@example.com", password: "short", name: "Alice"}),
        });
        assert.equal(regBadPw.status, 400);

        const regA = await fetch(`${srv.url}/api/auth/register`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({email: "alice@example.com", password: "password-alice-123", name: "Alice"}),
        });
        assert.equal(regA.status, 201);
        let cookieA = extractCookiePair(regA);
        const regAJson = (await regA.json()) as {
            user: {id: string; email: string; name: string};
            workspaces: Array<{id: string; name: string; tier: string; role: string}>;
        };
        assert.equal(regAJson.user.email, "alice@example.com");
        assert.ok(regAJson.workspaces.some(w => w.id.startsWith("ws-personal-") && w.tier === "personal" && w.role === "owner"));
        assert.ok(regAJson.workspaces.some(w => w.id === "default" && w.role === "owner"));

        // Duplicate email returns 409
        const regDup = await fetch(`${srv.url}/api/auth/register`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({email: "ALICE@example.com", password: "password-alice-123"}),
        });
        assert.equal(regDup.status, 409);

        // Authenticated /api/auth/me
        const meA = await fetch(`${srv.url}/api/auth/me`, {headers: {cookie: cookieA}});
        assert.equal(meA.status, 200);
        const meAJson = (await meA.json()) as {
            setupRequired: boolean;
            authenticated: boolean;
            user: {id: string; email: string};
            workspaces: Array<{id: string; tier: string; role: string}>;
        };
        assert.equal(meAJson.setupRequired, false);
        assert.equal(meAJson.authenticated, true);
        assert.equal(meAJson.user.id, regAJson.user.id);
        assert.ok(meAJson.workspaces.some(w => w.tier === "personal"));

        // Logout invalidates session
        const logoutRes = await fetch(`${srv.url}/api/auth/logout`, {
            method: "POST",
            headers: {cookie: cookieA},
        });
        assert.equal(logoutRes.status, 200);
        assert.ok((logoutRes.headers.get("set-cookie") ?? "").includes("Max-Age=0"));

        const meAfterLogout = await fetch(`${srv.url}/api/auth/me`, {headers: {cookie: cookieA}});
        assert.equal(((await meAfterLogout.json()) as {authenticated: boolean}).authenticated, false);

        // Login with wrong password -> 401
        const badLogin = await fetch(`${srv.url}/api/auth/login`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({email: "alice@example.com", password: "wrong-password-999"}),
        });
        assert.equal(badLogin.status, 401);

        // Login with right password -> 200 + fresh session cookie
        const goodLogin = await fetch(`${srv.url}/api/auth/login`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({email: "alice@example.com", password: "password-alice-123"}),
        });
        assert.equal(goodLogin.status, 200);
        cookieA = extractCookiePair(goodLogin);

        // 3) User A creates a company workspace; User B registers separately -> User B gets 403 accessing User A's company workspace
        const createCoRes = await fetch(`${srv.url}/api/workspaces`, {
            method: "POST",
            headers: {"content-type": "application/json", cookie: cookieA},
            body: JSON.stringify({id: "acme-corp", name: "Acme Corp", tier: "company"}),
        });
        assert.equal(createCoRes.status, 201);
        const companyWsId = "acme-corp";

        // Seed a doc in Acme Corp so MCP/read tests have real content
        const seedRes = await seedDocWithCookie(srv.url, companyWsId, "doc-roadmap", "Acme Q4 Roadmap", cookieA);
        assert.equal(seedRes.status, 200);

        const regB = await fetch(`${srv.url}/api/auth/register`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({email: "bob@example.com", password: "password-bob-123", name: "Bob"}),
        });
        assert.equal(regB.status, 201);
        const cookieB = extractCookiePair(regB);
        const regBJson = (await regB.json()) as {
            user: {id: string; email: string};
            workspaces: Array<{id: string; tier: string}>;
        };
        const bobPersonalWsId = regBJson.workspaces[0]!.id;

        // Bob's GET /api/workspaces must NOT leak Alice's workspaces
        const bobWsList = (await (
            await fetch(`${srv.url}/api/workspaces`, {headers: {cookie: cookieB}})
        ).json()) as {workspaces: Array<{id: string}>};
        assert.deepEqual(bobWsList.workspaces.map(w => w.id), [bobPersonalWsId]);

        // Bob gets 403 trying to access Acme Corp audit, MCP, units, PATCH/DELETE
        assert.equal(
            (await fetch(`${srv.url}/api/w/${companyWsId}/audit`, {headers: {cookie: cookieB}})).status,
            403,
        );
        assert.equal(
            (
                await fetch(`${srv.url}/api/w/${companyWsId}/mcp`, {
                    method: "POST",
                    headers: {"content-type": "application/json", cookie: cookieB},
                    body: JSON.stringify({jsonrpc: "2.0", id: 1, method: "tools/list"}),
                })
            ).status,
            403,
        );
        assert.equal(
            (
                await fetch(`${srv.url}/api/workspaces/${companyWsId}`, {
                    method: "PATCH",
                    headers: {"content-type": "application/json", cookie: cookieB},
                    body: JSON.stringify({name: "Hijacked"}),
                })
            ).status,
            403,
        );

        // 4) User A invites Bob as "viewer" -> Bob accepts -> Bob can see & read workspace, but gets 403 on mutations
        const invRes = await fetch(`${srv.url}/api/w/${companyWsId}/invitations`, {
            method: "POST",
            headers: {"content-type": "application/json", cookie: cookieA},
            body: JSON.stringify({email: "bob@example.com", role: "viewer"}),
        });
        assert.equal(invRes.status, 201);
        const invJson = (await invRes.json()) as {
            invitation: {id: string; role: string};
            token: string;
            invitePath: string;
        };
        assert.ok(invJson.token.startsWith("bo_inv_"));
        assert.equal(invJson.invitePath, `/?invite=${invJson.token}`);

        // Unauthenticated accept returns 401
        assert.equal(
            (await fetch(`${srv.url}/api/invitations/${encodeURIComponent(invJson.token)}/accept`, {method: "POST"}))
                .status,
            401,
        );

        // Bob accepts invitation
        const acceptRes = await fetch(`${srv.url}/api/invitations/${encodeURIComponent(invJson.token)}/accept`, {
            method: "POST",
            headers: {cookie: cookieB},
        });
        assert.equal(acceptRes.status, 200);
        const acceptJson = (await acceptRes.json()) as {
            membership: {workspaceId: string; userId: string; role: string};
            workspace: {id: string; name: string};
        };
        assert.equal(acceptJson.membership.workspaceId, companyWsId);
        assert.equal(acceptJson.membership.role, "viewer");
        assert.equal(acceptJson.workspace.id, companyWsId);

        // Re-accepting the same token returns 404/410
        const replayAccept = await fetch(`${srv.url}/api/invitations/${encodeURIComponent(invJson.token)}/accept`, {
            method: "POST",
            headers: {cookie: cookieB},
        });
        assert.ok(replayAccept.status === 404 || replayAccept.status === 410);

        // Bob now sees Acme Corp in GET /api/workspaces with role "viewer"
        const bobWsAfter = (await (
            await fetch(`${srv.url}/api/workspaces`, {headers: {cookie: cookieB}})
        ).json()) as {workspaces: Array<{id: string; role: string}>};
        assert.equal(bobWsAfter.workspaces.find(w => w.id === companyWsId)?.role, "viewer");

        // Bob can read audit, units, members, and read-only MCP
        assert.equal(
            (await fetch(`${srv.url}/api/w/${companyWsId}/audit`, {headers: {cookie: cookieB}})).status,
            200,
        );
        assert.equal(
            (await fetch(`${srv.url}/api/w/${companyWsId}/members`, {headers: {cookie: cookieB}})).status,
            200,
        );
        const bobReadMcp = await fetch(`${srv.url}/api/w/${companyWsId}/mcp`, {
            method: "POST",
            headers: {"content-type": "application/json", cookie: cookieB},
            body: JSON.stringify({
                jsonrpc: "2.0",
                id: 2,
                method: "tools/call",
                params: {name: "unit_read_slice", arguments: {unitId: "doc-roadmap"}},
            }),
        });
        assert.equal(bobReadMcp.status, 200);

        // Bob (viewer) is blocked (403) on mutating HTTP & mutating MCP calls
        const bobMutateDoc = await seedDocWithCookie(srv.url, companyWsId, "doc-roadmap", "Unauthorized edit", cookieB);
        assert.equal(bobMutateDoc.status, 403);

        const bobMutateMcp = await fetch(`${srv.url}/api/w/${companyWsId}/mcp`, {
            method: "POST",
            headers: {"content-type": "application/json", cookie: cookieB},
            body: JSON.stringify({
                jsonrpc: "2.0",
                id: 3,
                method: "tools/call",
                params: {name: "doc_append_section", arguments: {unitId: "doc-roadmap", heading: "Blocked"}},
            }),
        });
        assert.equal(bobMutateMcp.status, 403);

        // Bob (viewer) cannot manage invitations or agent tokens
        assert.equal(
            (await fetch(`${srv.url}/api/w/${companyWsId}/invitations`, {headers: {cookie: cookieB}})).status,
            403,
        );
        assert.equal(
            (await fetch(`${srv.url}/api/w/${companyWsId}/agent-tokens`, {headers: {cookie: cookieB}})).status,
            403,
        );

        // 5) User A issues a DB-backed MCP token (bo_live_...)
        const tokRes = await fetch(`${srv.url}/api/w/${companyWsId}/agent-tokens`, {
            method: "POST",
            headers: {"content-type": "application/json", cookie: cookieA},
            body: JSON.stringify({name: "CI Docs Bot", actor: "ci-docs-bot", role: "editor"}),
        });
        assert.equal(tokRes.status, 201);
        const tokJson = (await tokRes.json()) as {
            token: string;
            record: {id: string; workspaceId: string; actor: string; role: string};
        };
        assert.ok(tokJson.token.startsWith("bo_live_"));
        assert.equal(tokJson.record.workspaceId, companyWsId);
        assert.equal(tokJson.record.actor, "ci-docs-bot");

        // Listing agent tokens never exposes plaintext token or tokenHash
        const listTokRes = await fetch(`${srv.url}/api/w/${companyWsId}/agent-tokens`, {headers: {cookie: cookieA}});
        assert.equal(listTokRes.status, 200);
        const listTokText = await listTokRes.text();
        assert.ok(!listTokText.includes(tokJson.token));
        assert.ok(!listTokText.includes("tokenHash"));

        // Direct write on company workspace with bo_live_... is authenticated AND blocked with -32004 POLICY_WORKTREE_REQUIRED!
        const agentDirectWrite = await fetch(`${srv.url}/api/w/${companyWsId}/mcp`, {
            method: "POST",
            headers: {
                "content-type": "application/json",
                authorization: `Bearer ${tokJson.token}`,
            },
            body: JSON.stringify({
                jsonrpc: "2.0",
                id: 10,
                method: "tools/call",
                params: {
                    name: "doc_append_section",
                    arguments: {unitId: "doc-roadmap", heading: "Direct AI Write"},
                },
            }),
        });
        assert.equal(agentDirectWrite.status, 200);
        const agentDirectJson = (await agentDirectWrite.json()) as {error?: {code: number; message: string}};
        assert.equal(agentDirectJson.error?.code, -32004);
        assert.ok(agentDirectJson.error?.message.includes("POLICY_WORKTREE_REQUIRED"));

        // Read-only MCP call with bo_live_... succeeds
        const agentRead = await fetch(`${srv.url}/api/w/${companyWsId}/mcp`, {
            method: "POST",
            headers: {
                "content-type": "application/json",
                authorization: `Bearer ${tokJson.token}`,
            },
            body: JSON.stringify({
                jsonrpc: "2.0",
                id: 11,
                method: "tools/call",
                params: {name: "unit_read_slice", arguments: {unitId: "doc-roadmap"}},
            }),
        });
        assert.equal(agentRead.status, 200);
        const agentReadJson = (await agentRead.json()) as {error?: unknown; result?: unknown};
        assert.equal(agentReadJson.error, undefined);
        assert.ok(agentReadJson.result);

        // Using the SAME token against a DIFFERENT workspace returns 403 (strict tenant isolation!)
        const crossTenantMcp = await fetch(`${srv.url}/api/w/${bobPersonalWsId}/mcp`, {
            method: "POST",
            headers: {
                "content-type": "application/json",
                authorization: `Bearer ${tokJson.token}`,
            },
            body: JSON.stringify({jsonrpc: "2.0", id: 12, method: "tools/list"}),
        });
        assert.equal(crossTenantMcp.status, 403);

        // After DELETE /api/w/:id/agent-tokens/:tokenId, the token immediately returns 401!
        const revokeRes = await fetch(
            `${srv.url}/api/w/${companyWsId}/agent-tokens/${encodeURIComponent(tokJson.record.id)}`,
            {method: "DELETE", headers: {cookie: cookieA}},
        );
        assert.equal(revokeRes.status, 200);

        const afterRevoke = await fetch(`${srv.url}/api/w/${companyWsId}/mcp`, {
            method: "POST",
            headers: {
                "content-type": "application/json",
                authorization: `Bearer ${tokJson.token}`,
            },
            body: JSON.stringify({jsonrpc: "2.0", id: 13, method: "tools/list"}),
        });
        assert.equal(afterRevoke.status, 401);

        // 6) Binary asset upload (raw binary + JSON base64) & authenticated download round-trip
        const pngBytes = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 1, 2, 3, 4, 5, 6]);
        // Viewer Bob cannot upload assets (403)
        const bobUpload = await fetch(`${srv.url}/api/w/${companyWsId}/assets`, {
            method: "POST",
            headers: {"content-type": "image/png", cookie: cookieB},
            body: pngBytes,
        });
        assert.equal(bobUpload.status, 403);

        // Owner Alice uploads raw binary PNG
        const uploadRes = await fetch(`${srv.url}/api/w/${companyWsId}/assets?filename=diagram.png`, {
            method: "POST",
            headers: {"content-type": "image/png", cookie: cookieA},
            body: pngBytes,
        });
        assert.equal(uploadRes.status, 201);
        const uploadJson = (await uploadRes.json()) as {
            key: string;
            size: number;
            contentType: string;
            url: string;
        };
        assert.equal(uploadJson.size, pngBytes.byteLength);
        assert.equal(uploadJson.contentType, "image/png");
        assert.equal(uploadJson.url, `/api/w/${companyWsId}/assets/${uploadJson.key}`);

        // Authenticated member (Alice & viewer Bob) can download exact bytes with private immutable cache headers
        const dlAlice = await fetch(`${srv.url}${uploadJson.url}`, {headers: {cookie: cookieA}});
        assert.equal(dlAlice.status, 200);
        assert.equal(dlAlice.headers.get("content-type"), "image/png");
        assert.equal(dlAlice.headers.get("cache-control"), "private, max-age=31536000, immutable");
        const dlBytes = new Uint8Array(await dlAlice.arrayBuffer());
        assert.deepEqual(dlBytes, pngBytes);

        const dlBob = await fetch(`${srv.url}${uploadJson.url}`, {headers: {cookie: cookieB}});
        assert.equal(dlBob.status, 200);

        // Unauthenticated download returns 401
        const dlUnauth = await fetch(`${srv.url}${uploadJson.url}`);
        assert.equal(dlUnauth.status, 401);

        // Non-member Carol gets 403 downloading the asset
        const regC = await fetch(`${srv.url}/api/auth/register`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({email: "carol@example.com", password: "password-carol-123", name: "Carol"}),
        });
        assert.equal(regC.status, 201);
        const cookieC = extractCookiePair(regC);
        const dlCarol = await fetch(`${srv.url}${uploadJson.url}`, {headers: {cookie: cookieC}});
        assert.equal(dlCarol.status, 403);

        // JSON base64 asset upload also round-trips exact bytes
        const b64Payload = Buffer.from("hello-pdf-bytes", "utf8");
        const b64Upload = await fetch(`${srv.url}/api/w/${companyWsId}/assets`, {
            method: "POST",
            headers: {"content-type": "application/json", cookie: cookieA},
            body: JSON.stringify({
                dataBase64: b64Payload.toString("base64"),
                contentType: "application/pdf",
                filename: "report.pdf",
            }),
        });
        assert.equal(b64Upload.status, 201);
        const b64Json = (await b64Upload.json()) as {url: string; contentType: string};
        assert.equal(b64Json.contentType, "application/pdf");
        const b64Dl = await fetch(`${srv.url}${b64Json.url}`, {headers: {cookie: cookieA}});
        assert.equal(b64Dl.status, 200);
        assert.equal(await b64Dl.text(), "hello-pdf-bytes");

        // 7) Restricted unit ACL check for non-admin human users + member role upgrade/removal
        // Upgrade Bob from viewer to editor via PATCH /api/w/:id/members/:userId
        const promoteBob = await fetch(
            `${srv.url}/api/w/${companyWsId}/members/${encodeURIComponent(regBJson.user.id)}`,
            {
                method: "PATCH",
                headers: {"content-type": "application/json", cookie: cookieA},
                body: JSON.stringify({role: "editor"}),
            },
        );
        assert.equal(promoteBob.status, 200);

        // Mark doc-secret as restricted and seed it as Alice (owner)
        await seedDocWithCookie(srv.url, companyWsId, "doc-secret", "Top Secret Board Notes", cookieA);
        await setUnitClassificationWithCookie(srv.url, companyWsId, "doc-secret", "restricted", cookieA);

        // Owner Alice can preview restricted doc without unit_acl
        const aliceRestrictedPreview = await fetch(`${srv.url}/api/w/${companyWsId}/preview/doc-secret.svg`, {
            headers: {cookie: cookieA},
        });
        assert.equal(aliceRestrictedPreview.status, 200);

        // Editor Bob WITHOUT unit_acl is blocked (403) from reading or writing restricted unit
        const bobRestrictedPreview = await fetch(`${srv.url}/api/w/${companyWsId}/preview/doc-secret.svg`, {
            headers: {cookie: cookieB},
        });
        assert.equal(bobRestrictedPreview.status, 403);
        const bobRestrictedErr = (await bobRestrictedPreview.json()) as {error: string};
        assert.ok(bobRestrictedErr.error.includes("restricted unit access denied"));

        // Grant Bob "read" unit_acl -> read succeeds (200), write still blocked (403)
        srv.sqlite!.setUnitAcl({
            workspaceId: companyWsId,
            unitId: "doc-secret",
            userId: regBJson.user.id,
            permission: "read",
        });
        assert.equal(
            (await fetch(`${srv.url}/api/w/${companyWsId}/preview/doc-secret.svg`, {headers: {cookie: cookieB}})).status,
            200,
        );
        assert.equal(
            (await seedDocWithCookie(srv.url, companyWsId, "doc-secret", "Blocked write", cookieB)).status,
            403,
        );

        // Remove Bob from workspace -> immediate 403 on workspace routes
        const removeBob = await fetch(
            `${srv.url}/api/w/${companyWsId}/members/${encodeURIComponent(regBJson.user.id)}`,
            {method: "DELETE", headers: {cookie: cookieA}},
        );
        assert.equal(removeBob.status, 200);
        assert.equal(
            (await fetch(`${srv.url}/api/w/${companyWsId}/audit`, {headers: {cookie: cookieB}})).status,
            403,
        );
    } finally {
        await srv.close();
        fs.rmSync(dataDir, {recursive: true, force: true});
    }
});

test("v2.1 allowSignup=false enforces invite-only registration and CLI parses auth flags", async () => {
    // Verify CLI flag & env parsing
    const cliDefault = parseServerCliArgs([], {});
    assert.equal(cliDefault.authMode, "auto");
    assert.equal(cliDefault.allowSignup, true);
    assert.equal(cliDefault.cookieSecure, false);

    const cliFlags = parseServerCliArgs(
        ["--storage", "sqlite", "--auth-mode", "accounts"],
        {OFFICE_ALLOW_SIGNUP: "0", COOKIE_SECURE: "1"},
    );
    assert.equal(cliFlags.storage, "sqlite");
    assert.equal(cliFlags.authMode, "accounts");
    assert.equal(cliFlags.allowSignup, false);
    assert.equal(cliFlags.cookieSecure, true);

    assert.equal(parseServerCliArgs(["--auth-mode=none"], {}).authMode, "none");
    assert.equal(parseServerCliArgs([], {OFFICE_AUTH_MODE: "accounts"}).authMode, "accounts");
    assert.throws(() => parseServerCliArgs(["--auth-mode", "invalid"], {}));

    // Verify allowSignup=false allows first admin user, blocks uninvited 2nd user, and allows invited 2nd user
    const dataDir = fs.mkdtempSync(path.join(os.tmpdir(), "doc-office-v21-invite-only-"));
    const srv = await startOfficeServer({
        port: 0,
        storage: "sqlite",
        authMode: "accounts",
        allowSignup: false,
        dataDir,
    });
    try {
        // First user registers even when allowSignup=false
        const firstReg = await fetch(`${srv.url}/api/auth/register`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({email: "admin@org.com", password: "admin-password-123", name: "Admin"}),
        });
        assert.equal(firstReg.status, 201);
        const adminCookie = extractCookiePair(firstReg);

        // Uninvited second user is blocked with 403
        const blockedReg = await fetch(`${srv.url}/api/auth/register`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({email: "outsider@org.com", password: "outsider-password-123"}),
        });
        assert.equal(blockedReg.status, 403);

        // Admin creates invitation -> invited user can register with inviteToken and immediately joins workspace
        const invRes = await fetch(`${srv.url}/api/w/default/invitations`, {
            method: "POST",
            headers: {"content-type": "application/json", cookie: adminCookie},
            body: JSON.stringify({email: "member@org.com", role: "editor"}),
        });
        assert.equal(invRes.status, 201);
        const {token: inviteToken} = (await invRes.json()) as {token: string};

        const invitedReg = await fetch(`${srv.url}/api/auth/register`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({
                email: "member@org.com",
                password: "member-password-123",
                name: "Member",
                inviteToken,
            }),
        });
        assert.equal(invitedReg.status, 201);
        const invitedJson = (await invitedReg.json()) as {
            workspaces: Array<{id: string; role: string}>;
        };
        assert.equal(invitedJson.workspaces.find(w => w.id === "default")?.role, "editor");
    } finally {
        await srv.close();
        fs.rmSync(dataDir, {recursive: true, force: true});
    }
});
