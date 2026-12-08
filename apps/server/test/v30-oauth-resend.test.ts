import test from "node:test";
import assert from "node:assert/strict";
import http from "node:http";
import type {AddressInfo} from "node:net";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import {ConsoleEmailAdapter, ResendEmailAdapter} from "../src/adapters/resend-mailer.ts";
import {startOfficeServer} from "../src/server.ts";

function extractCookie(res: Response): string {
    return (res.headers.get("set-cookie") ?? "").split(";")[0] ?? "";
}

async function startMockOAuthAndResendServer(): Promise<{
    baseUrl: string;
    resendPayloads: Array<{to: string[]; subject: string; html: string; auth?: string}>;
    close: () => Promise<void>;
}> {
    const resendPayloads: Array<{to: string[]; subject: string; html: string; auth?: string}> = [];
    const server = http.createServer(async (req, res) => {
        const url = new URL(req.url ?? "/", "http://127.0.0.1");
        if (req.method === "POST" && url.pathname === "/emails") {
            const chunks: Buffer[] = [];
            for await (const c of req) chunks.push(typeof c === "string" ? Buffer.from(c) : c);
            const body = JSON.parse(Buffer.concat(chunks).toString("utf8")) as {
                to: string[];
                subject: string;
                html: string;
            };
            resendPayloads.push({
                ...body,
                auth: typeof req.headers.authorization === "string" ? req.headers.authorization : undefined,
            });
            res.writeHead(200, {"content-type": "application/json"});
            res.end(JSON.stringify({id: "re_mock_123"}));
            return;
        }
        if (req.method === "POST" && url.pathname === "/google/token") {
            res.writeHead(200, {"content-type": "application/json"});
            res.end(JSON.stringify({access_token: "google-access-token"}));
            return;
        }
        if (req.method === "GET" && url.pathname === "/google/userinfo") {
            res.writeHead(200, {"content-type": "application/json"});
            res.end(
                JSON.stringify({
                    sub: "google-sub-999",
                    email: "oauth-user@barocss.com",
                    name: "OAuth Pioneer",
                    email_verified: true,
                }),
            );
            return;
        }
        if (req.method === "POST" && url.pathname === "/github/token") {
            res.writeHead(200, {"content-type": "application/json"});
            res.end(JSON.stringify({access_token: "github-access-token"}));
            return;
        }
        if (req.method === "GET" && url.pathname === "/github/user") {
            res.writeHead(200, {"content-type": "application/json"});
            res.end(JSON.stringify({id: 777123, login: "octo-dev", name: "Octo Dev", email: null}));
            return;
        }
        if (req.method === "GET" && url.pathname === "/github/emails") {
            res.writeHead(200, {"content-type": "application/json"});
            res.end(
                JSON.stringify([
                    {email: "oauth-user@barocss.com", primary: true, verified: true},
                ]),
            );
            return;
        }
        res.writeHead(404);
        res.end();
    });
    await new Promise<void>(resolve => server.listen(0, "127.0.0.1", resolve));
    const addr = server.address() as AddressInfo;
    return {
        baseUrl: `http://127.0.0.1:${addr.port}`,
        resendPayloads,
        close: () => new Promise<void>((resolve, reject) => server.close(err => (err ? reject(err) : resolve()))),
    };
}

test("ResendEmailAdapter posts authenticated email payloads to Resend API", async () => {
    const mock = await startMockOAuthAndResendServer();
    try {
        const resend = new ResendEmailAdapter({
            apiKey: "re_test_secret",
            from: "BaroCSS <noreply@barocss.com>",
            apiBaseUrl: mock.baseUrl,
        });
        const sent = await resend.send({
            to: "user@example.com",
            subject: "Welcome to BaroCSS Office",
            html: "<p>Hello!</p>",
            text: "Hello!",
        });
        assert.equal(sent.id, "re_mock_123");
        assert.equal(sent.provider, "resend");
        assert.equal(mock.resendPayloads.length, 1);
        assert.equal(mock.resendPayloads[0]!.auth, "Bearer re_test_secret");
        assert.deepEqual(mock.resendPayloads[0]!.to, ["user@example.com"]);
    } finally {
        await mock.close();
    }
});

test("Google & GitHub OAuth 2.0 sign-in, account linking, email verification, password reset, and invite emails", async () => {
    const mock = await startMockOAuthAndResendServer();
    const mailer = new ConsoleEmailAdapter({silent: true});
    const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "barocss-oauth-51-"));
    const srv = await startOfficeServer({
        dataDir: tmpDir,
        storage: "sqlite",
        authMode: "accounts",
        port: 0,
        mailer,
        oauth: {
            google: {
                clientId: "g-client",
                clientSecret: "g-secret",
                authorizeUrl: `${mock.baseUrl}/google/authorize`,
                tokenUrl: `${mock.baseUrl}/google/token`,
                userInfoUrl: `${mock.baseUrl}/google/userinfo`,
            },
            github: {
                clientId: "gh-client",
                clientSecret: "gh-secret",
                authorizeUrl: `${mock.baseUrl}/github/authorize`,
                tokenUrl: `${mock.baseUrl}/github/token`,
                userInfoUrl: `${mock.baseUrl}/github/user`,
                emailsUrl: `${mock.baseUrl}/github/emails`,
            },
        },
    });
    try {
        // 1) /api/auth/me exposes configured OAuth providers
        const me0 = (await (await fetch(`${srv.url}/api/auth/me`)).json()) as {
            oauthProviders: string[];
            emailProvider: string;
        };
        assert.deepEqual(me0.oauthProviders, ["google", "github"]);
        assert.equal(me0.emailProvider, "console");

        // 2) Google OAuth start -> 302 redirect with CSRF state -> callback creates user & sets session cookie
        const startGoogle = await fetch(`${srv.url}/api/auth/oauth/google`, {redirect: "manual"});
        assert.equal(startGoogle.status, 302);
        const loc = new URL(startGoogle.headers.get("location")!);
        const state = loc.searchParams.get("state")!;
        assert.ok(state.length > 10);

        const cbGoogle = await fetch(
            `${srv.url}/api/auth/oauth/google/callback?code=mock-code&state=${encodeURIComponent(state)}`,
            {redirect: "manual"},
        );
        assert.equal(cbGoogle.status, 302);
        assert.equal(cbGoogle.headers.get("location"), "/workspace");
        const googleCookie = extractCookie(cbGoogle);
        assert.ok(googleCookie.includes("barocss_session="));

        // Reusing the same state fails with 400 (single-use CSRF protection)
        const replayCb = await fetch(
            `${srv.url}/api/auth/oauth/google/callback?code=mock-code&state=${encodeURIComponent(state)}`,
            {redirect: "manual"},
        );
        assert.equal(replayCb.status, 400);

        const meAfterGoogle = (await (
            await fetch(`${srv.url}/api/auth/me`, {headers: {cookie: googleCookie}})
        ).json()) as {
            authenticated: boolean;
            user: {id: string; email: string; emailVerifiedAt: string | null};
            workspaces: Array<{id: string}>;
        };
        assert.equal(meAfterGoogle.authenticated, true);
        assert.equal(meAfterGoogle.user.email, "oauth-user@barocss.com");
        assert.notEqual(meAfterGoogle.user.emailVerifiedAt, null);

        // 3) GitHub OAuth links automatically to the SAME user by verified primary email
        const startGh = await fetch(`${srv.url}/api/auth/oauth/github`, {redirect: "manual"});
        const ghState = new URL(startGh.headers.get("location")!).searchParams.get("state")!;
        const cbGh = await fetch(
            `${srv.url}/api/auth/oauth/github/callback?code=gh-code&state=${encodeURIComponent(ghState)}`,
            {redirect: "manual"},
        );
        assert.equal(cbGh.status, 302);
        assert.equal(srv.sqlite!.countUsers(), 1); // Linked, NOT duplicated!

        // 4) Email verification token request + confirm
        const reqVerify = await fetch(`${srv.url}/api/auth/verify-email/request`, {
            method: "POST",
            headers: {cookie: googleCookie},
        });
        assert.equal(reqVerify.status, 200);
        const verifyMail = mailer.sent[mailer.sent.length - 1]!;
        const verifyTokenMatch = /verify_token=([^&\s"<]+)/.exec(verifyMail.text ?? verifyMail.html);
        assert.ok(verifyTokenMatch?.[1]);
        const confirmVerify = await fetch(`${srv.url}/api/auth/verify-email/confirm`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({token: decodeURIComponent(verifyTokenMatch![1]!)}),
        });
        assert.equal(confirmVerify.status, 200);
        // Single-use token cannot be confirmed twice
        assert.equal(
            (
                await fetch(`${srv.url}/api/auth/verify-email/confirm`, {
                    method: "POST",
                    headers: {"content-type": "application/json"},
                    body: JSON.stringify({token: decodeURIComponent(verifyTokenMatch![1]!)}),
                })
            ).status,
            400,
        );

        // 5) Workspace invitation dispatches email via mailer
        const wsId = meAfterGoogle.workspaces[0]!.id;
        const invRes = await fetch(`${srv.url}/api/w/${wsId}/invitations`, {
            method: "POST",
            headers: {"content-type": "application/json", cookie: googleCookie},
            body: JSON.stringify({email: "teammate@barocss.com", role: "editor"}),
        });
        assert.equal(invRes.status, 201);
        const invData = (await invRes.json()) as {emailDispatched: boolean};
        assert.equal(invData.emailDispatched, true);
        assert.equal(mailer.sent[mailer.sent.length - 1]!.to, "teammate@barocss.com");

        // 6) Password reset request + confirm revokes old sessions & allows login with new password
        const reqReset = await fetch(`${srv.url}/api/auth/password-reset/request`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({email: "oauth-user@barocss.com"}),
        });
        assert.equal(reqReset.status, 200);
        const resetMail = mailer.sent[mailer.sent.length - 1]!;
        const resetTokenMatch = /reset_token=([^&\s"<]+)/.exec(resetMail.text ?? resetMail.html);
        assert.ok(resetTokenMatch?.[1]);

        const confirmReset = await fetch(`${srv.url}/api/auth/password-reset/confirm`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({
                token: decodeURIComponent(resetTokenMatch![1]!),
                newPassword: "new-strong-password-2026",
            }),
        });
        assert.equal(confirmReset.status, 200);

        // Old session cookie was revoked on password reset
        const meRevoked = (await (
            await fetch(`${srv.url}/api/auth/me`, {headers: {cookie: googleCookie}})
        ).json()) as {authenticated: boolean};
        assert.equal(meRevoked.authenticated, false);

        // Login with new password succeeds
        const loginNew = await fetch(`${srv.url}/api/auth/login`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({
                email: "oauth-user@barocss.com",
                password: "new-strong-password-2026",
            }),
        });
        assert.equal(loginNew.status, 200);
    } finally {
        await srv.close();
        await mock.close();
        fs.rmSync(tmpDir, {recursive: true, force: true});
    }
});
