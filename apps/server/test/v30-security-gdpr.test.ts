import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import {startOfficeServer} from "../src/server.ts";
import type {OfficeServerHandle} from "../src/server.ts";
import {parseServerCliArgs} from "../src/cli.ts";
import {SlidingWindowRateLimiter} from "../src/security.ts";

function makeTmpDir(): string {
    return fs.mkdtempSync(path.join(os.tmpdir(), "barocss-office-sec-"));
}

function extractSessionCookie(res: Response): string {
    const raw = res.headers.get("set-cookie") ?? "";
    return raw.split(";")[0] ?? "";
}

async function withServer(
    options: Parameters<typeof startOfficeServer>[0],
    fn: (srv: OfficeServerHandle) => Promise<void>,
): Promise<void> {
    const dataDir = makeTmpDir();
    const srv = await startOfficeServer({...options, dataDir, port: 0});
    try {
        await fn(srv);
    } finally {
        await srv.close();
        fs.rmSync(dataDir, {recursive: true, force: true});
    }
}

test("SlidingWindowRateLimiter enforces sliding-window expiry accurately", () => {
    const limiter = new SlidingWindowRateLimiter({maxRequests: 2, windowMs: 10_000});
    const t0 = 1_000_000;
    assert.equal(limiter.consume("ip:1.1.1.1", t0).allowed, true);
    assert.equal(limiter.consume("ip:1.1.1.1", t0 + 1_000).allowed, true);

    const blocked = limiter.consume("ip:1.1.1.1", t0 + 2_000);
    assert.equal(blocked.allowed, false);
    assert.equal(blocked.remaining, 0);
    assert.equal(blocked.retryAfterSeconds, 8);

    // Once t0 falls out of the 10s window, the next request succeeds
    const allowedAgain = limiter.consume("ip:1.1.1.1", t0 + 10_001);
    assert.equal(allowedAgain.allowed, true);
    assert.equal(allowedAgain.remaining, 0);
});

test("parseServerCliArgs parses TRUST_PROXY and CORS_ALLOWED_ORIGINS", () => {
    const parsed = parseServerCliArgs(
        [],
        {
            TRUST_PROXY: "1",
            CORS_ALLOWED_ORIGINS: "https://app.barocss.com, https://office.barocss.com/",
        },
        "/tmp",
    );
    assert.equal(parsed.trustProxy, true);
    assert.deepEqual(parsed.corsAllowedOrigins, [
        "https://app.barocss.com",
        "https://office.barocss.com/",
    ]);
});

test("rate-limits /api/auth/login per IP and respects TRUST_PROXY=1 forwarding headers", async () => {
    await withServer(
        {
            storage: "sqlite",
            authMode: "accounts",
            trustProxy: true,
            rateLimits: {authMaxPerMinute: 2, mcpMaxPerMinute: 10, windowMs: 60_000},
        },
        async srv => {
            const loginAttempt = (ipHeader: Record<string, string>) =>
                fetch(`${srv.url}/api/auth/login`, {
                    method: "POST",
                    headers: {"content-type": "application/json", ...ipHeader},
                    body: JSON.stringify({email: "nobody@example.com", password: "wrong-password"}),
                });

            // Client A via fly-client-ip hits limit after 2 attempts
            const r1 = await loginAttempt({"fly-client-ip": "203.0.113.10"});
            assert.equal(r1.status, 401);
            assert.equal(r1.headers.get("x-ratelimit-limit"), "2");
            assert.equal(r1.headers.get("x-ratelimit-remaining"), "1");

            const r2 = await loginAttempt({"fly-client-ip": "203.0.113.10"});
            assert.equal(r2.status, 401);
            assert.equal(r2.headers.get("x-ratelimit-remaining"), "0");

            const r3 = await loginAttempt({"fly-client-ip": "203.0.113.10"});
            assert.equal(r3.status, 429);
            assert.ok(Number(r3.headers.get("retry-after")) >= 1);

            // Client B via x-forwarded-for has its own separate rate-limit bucket
            const rOther = await loginAttempt({"x-forwarded-for": "198.51.100.7, 10.0.0.1"});
            assert.equal(rOther.status, 401);
            assert.equal(rOther.headers.get("x-ratelimit-remaining"), "1");
        },
    );
});

test("ignores spoofed x-forwarded-for when trustProxy is false and emits HSTS when behind HTTPS proxy", async () => {
    await withServer(
        {
            storage: "sqlite",
            authMode: "accounts",
            trustProxy: false,
            rateLimits: {authMaxPerMinute: 2, mcpMaxPerMinute: 10, windowMs: 60_000},
        },
        async srv => {
            await fetch(`${srv.url}/api/auth/login`, {
                method: "POST",
                headers: {"content-type": "application/json", "x-forwarded-for": "1.1.1.1"},
                body: JSON.stringify({email: "a@b.com", password: "wrong"}),
            });
            await fetch(`${srv.url}/api/auth/login`, {
                method: "POST",
                headers: {"content-type": "application/json", "x-forwarded-for": "2.2.2.2"},
                body: JSON.stringify({email: "a@b.com", password: "wrong"}),
            });
            const spoofed3 = await fetch(`${srv.url}/api/auth/login`, {
                method: "POST",
                headers: {"content-type": "application/json", "x-forwarded-for": "3.3.3.3"},
                body: JSON.stringify({email: "a@b.com", password: "wrong"}),
            });
            assert.equal(spoofed3.status, 429);
        },
    );

    await withServer(
        {
            storage: "sqlite",
            authMode: "accounts",
            trustProxy: true,
        },
        async srv => {
            const regRes = await fetch(`${srv.url}/api/auth/register`, {
                method: "POST",
                headers: {
                    "content-type": "application/json",
                    "x-forwarded-proto": "https",
                    "fly-client-ip": "203.0.113.55",
                },
                body: JSON.stringify({
                    email: "proxy@barocss.com",
                    password: "password123",
                    name: "Proxy User",
                }),
            });
            assert.equal(regRes.status, 201);
            assert.match(regRes.headers.get("strict-transport-security") ?? "", /max-age=/);
            assert.match(regRes.headers.get("set-cookie") ?? "", /Secure/);
        },
    );
});

test("enforces strict CORS/Origin allowlist on preflight and mutating requests + security headers", async () => {
    await withServer(
        {
            storage: "sqlite",
            authMode: "accounts",
            corsAllowedOrigins: ["https://app.barocss.com"],
        },
        async srv => {
            const health = await fetch(`${srv.url}/api/health`, {
                headers: {origin: "https://app.barocss.com"},
            });
            assert.equal(health.status, 200);
            assert.equal(health.headers.get("access-control-allow-origin"), "https://app.barocss.com");
            assert.equal(health.headers.get("x-content-type-options"), "nosniff");
            assert.equal(health.headers.get("x-frame-options"), "SAMEORIGIN");
            assert.equal(health.headers.get("referrer-policy"), "strict-origin-when-cross-origin");
            const healthJson = (await health.json()) as {corsRestricted: boolean; trustProxy: boolean};
            assert.equal(healthJson.corsRestricted, true);
            assert.equal(healthJson.trustProxy, false);

            // Disallowed origin preflight -> 403
            const badPreflight = await fetch(`${srv.url}/api/auth/login`, {
                method: "OPTIONS",
                headers: {origin: "https://evil.example"},
            });
            assert.equal(badPreflight.status, 403);
            assert.equal(badPreflight.headers.get("access-control-allow-origin"), null);

            // Disallowed origin mutating POST -> 403 CSRF guard
            const badPost = await fetch(`${srv.url}/api/auth/login`, {
                method: "POST",
                headers: {
                    "content-type": "application/json",
                    origin: "https://evil.example",
                },
                body: JSON.stringify({email: "a@b.com", password: "password123"}),
            });
            assert.equal(badPost.status, 403);

            // Allowed origin mutating POST passes CORS check (reaches auth handler)
            const okPost = await fetch(`${srv.url}/api/auth/login`, {
                method: "POST",
                headers: {
                    "content-type": "application/json",
                    origin: "https://app.barocss.com",
                },
                body: JSON.stringify({email: "a@b.com", password: "password123"}),
            });
            assert.equal(okPost.status, 401);
            assert.equal(okPost.headers.get("access-control-allow-origin"), "https://app.barocss.com");
        },
    );
});

test("rate-limits /api/mcp independently per agent token", async () => {
    await withServer(
        {
            storage: "sqlite",
            authMode: "accounts",
            rateLimits: {authMaxPerMinute: 30, mcpMaxPerMinute: 2, windowMs: 60_000},
        },
        async srv => {
            const reg = await fetch(`${srv.url}/api/auth/register`, {
                method: "POST",
                headers: {"content-type": "application/json"},
                body: JSON.stringify({email: "owner@barocss.com", password: "password123", name: "Owner"}),
            });
            const cookie = extractSessionCookie(reg);
            const regData = (await reg.json()) as {workspaces: Array<{id: string}>};
            const wsId = regData.workspaces[0]!.id;

            const createToken = async (name: string) => {
                const res = await fetch(`${srv.url}/api/w/${wsId}/agent-tokens`, {
                    method: "POST",
                    headers: {"content-type": "application/json", cookie},
                    body: JSON.stringify({name, role: "editor"}),
                });
                const data = (await res.json()) as {token: string};
                return data.token;
            };

            const tokenA = await createToken("Agent A");
            const tokenB = await createToken("Agent B");

            const callMcp = (token: string) =>
                fetch(`${srv.url}/api/w/${wsId}/api/mcp`, {
                    method: "POST",
                    headers: {
                        "content-type": "application/json",
                        authorization: `Bearer ${token}`,
                    },
                    body: JSON.stringify({jsonrpc: "2.0", id: 1, method: "tools/list"}),
                });

            assert.equal((await callMcp(tokenA)).status, 200);
            assert.equal((await callMcp(tokenA)).status, 200);
            const limitedA = await callMcp(tokenA);
            assert.equal(limitedA.status, 429);
            const limitedBody = (await limitedA.json()) as {error?: {code?: number}};
            assert.equal(limitedBody.error?.code, -32029);

            // Token B has its own quota and still succeeds
            assert.equal((await callMcp(tokenB)).status, 200);
        },
    );
});

test("supports GDPR self-service account JSON export and permanent account deletion", async () => {
    await withServer(
        {
            storage: "sqlite",
            authMode: "accounts",
        },
        async srv => {
            // Unauthenticated export/delete -> 401
            assert.equal((await fetch(`${srv.url}/api/auth/account/export`)).status, 401);
            assert.equal(
                (
                    await fetch(`${srv.url}/api/auth/account`, {
                        method: "DELETE",
                        headers: {"content-type": "application/json"},
                        body: JSON.stringify({password: "password123"}),
                    })
                ).status,
                401,
            );

            // Register Alice (user 1) & Bob (user 2)
            const regAlice = await fetch(`${srv.url}/api/auth/register`, {
                method: "POST",
                headers: {"content-type": "application/json"},
                body: JSON.stringify({
                    email: "alice@barocss.com",
                    password: "alice-password-123",
                    name: "Alice",
                    createTeamWorkspace: true,
                    teamWorkspaceName: "Shared Team",
                }),
            });
            assert.equal(regAlice.status, 201);
            const aliceCookie = extractSessionCookie(regAlice);
            const aliceData = (await regAlice.json()) as {
                user: {id: string; email: string};
                workspaces: Array<{id: string; tier: string}>;
            };
            const alicePersonalWs = aliceData.workspaces.find(w => w.tier === "personal")!.id;
            const sharedTeamWs = aliceData.workspaces.find(w => w.tier === "team" && w.id !== "default")!.id;

            // Alice creates an agent token in her personal workspace
            await fetch(`${srv.url}/api/w/${alicePersonalWs}/agent-tokens`, {
                method: "POST",
                headers: {"content-type": "application/json", cookie: aliceCookie},
                body: JSON.stringify({name: "Alice Bot", role: "editor"}),
            });

            // Register Bob and add him to sharedTeamWs so it survives Alice's deletion
            const regBob = await fetch(`${srv.url}/api/auth/register`, {
                method: "POST",
                headers: {"content-type": "application/json"},
                body: JSON.stringify({
                    email: "bob@barocss.com",
                    password: "bob-password-123",
                    name: "Bob",
                }),
            });
            const bobData = (await regBob.json()) as {user: {id: string}};
            srv.sqlite!.upsertMembership({
                workspaceId: sharedTeamWs,
                userId: bobData.user.id,
                role: "admin",
            });

            // 1) GDPR Export for Alice
            const exportRes = await fetch(`${srv.url}/api/auth/account/export`, {
                headers: {cookie: aliceCookie},
            });
            assert.equal(exportRes.status, 200);
            assert.match(
                exportRes.headers.get("content-disposition") ?? "",
                new RegExp(`barocss-account-${aliceData.user.id}\\.json`),
            );
            const exportText = await exportRes.text();
            assert.equal(exportText.includes("passwordHash"), false);
            assert.equal(exportText.includes("scrypt$"), false);
            assert.equal(exportText.includes("tokenHash"), false);

            const exported = JSON.parse(exportText) as {
                schemaVersion: string;
                user: {id: string; email: string};
                workspaces: Array<{id: string}>;
                sessions: Array<{createdAt: string}>;
                agentTokens: Array<{name: string}>;
            };
            assert.equal(exported.schemaVersion, "barocss-office-gdpr-export-v1");
            assert.equal(exported.user.email, "alice@barocss.com");
            assert.equal(exported.workspaces.some(w => w.id === alicePersonalWs), true);
            assert.ok(exported.sessions.length >= 1);
            assert.equal(exported.agentTokens.some(t => t.name === "Alice Bot"), true);

            // 2) Wrong password rejected on account delete
            const badPassDel = await fetch(`${srv.url}/api/auth/account`, {
                method: "DELETE",
                headers: {"content-type": "application/json", cookie: aliceCookie},
                body: JSON.stringify({password: "wrong-password", confirmEmail: "alice@barocss.com"}),
            });
            assert.equal(badPassDel.status, 401);

            // 3) Mismatched confirmation email rejected
            const badEmailDel = await fetch(`${srv.url}/api/auth/account`, {
                method: "DELETE",
                headers: {"content-type": "application/json", cookie: aliceCookie},
                body: JSON.stringify({password: "alice-password-123", confirmEmail: "bob@barocss.com"}),
            });
            assert.equal(badEmailDel.status, 400);

            // 4) Valid account deletion succeeds, removes personal workspace, preserves shared workspace
            const okDel = await fetch(`${srv.url}/api/auth/account`, {
                method: "DELETE",
                headers: {"content-type": "application/json", cookie: aliceCookie},
                body: JSON.stringify({password: "alice-password-123", confirmEmail: "alice@barocss.com"}),
            });
            assert.equal(okDel.status, 200);
            assert.match(okDel.headers.get("set-cookie") ?? "", /Max-Age=0/);
            const delPayload = (await okDel.json()) as {
                ok: boolean;
                deleted: boolean;
                deletedWorkspaceIds: string[];
                revokedSessionCount: number;
            };
            assert.equal(delPayload.ok, true);
            assert.equal(delPayload.deleted, true);
            assert.equal(delPayload.deletedWorkspaceIds.includes(alicePersonalWs), true);
            assert.equal(delPayload.deletedWorkspaceIds.includes(sharedTeamWs), false);
            assert.ok(delPayload.revokedSessionCount >= 1);

            // Alice's session is invalidated
            const meAfter = await fetch(`${srv.url}/api/auth/me`, {headers: {cookie: aliceCookie}});
            const meJson = (await meAfter.json()) as {authenticated: boolean; user: unknown};
            assert.equal(meJson.authenticated, false);
            assert.equal(meJson.user, null);

            // Shared team workspace still exists with Bob as member
            assert.notEqual(srv.sqlite!.getWorkspace(sharedTeamWs), null);
            assert.equal(srv.sqlite!.getWorkspace(alicePersonalWs), null);
            assert.notEqual(srv.sqlite!.getMembership(sharedTeamWs, bobData.user.id), null);
        },
    );
});
