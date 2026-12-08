import test from "node:test";
import assert from "node:assert/strict";
import crypto from "node:crypto";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import {startOfficeServer} from "../src/server.ts";

function extractCookie(res: Response): string {
    return (res.headers.get("set-cookie") ?? "").split(";")[0] ?? "";
}

function signPolar(rawBody: string, secret: string, webhookId = "msg_1", timestamp = "1765000000") {
    const sig = crypto
        .createHmac("sha256", secret)
        .update(`${webhookId}.${timestamp}.${rawBody}`, "utf8")
        .digest("base64");
    return {
        "webhook-id": webhookId,
        "webhook-timestamp": timestamp,
        "webhook-signature": `v1,${sig}`,
    };
}

function signLemonSqueezy(rawBody: string, secret: string) {
    return {
        "x-signature": crypto.createHmac("sha256", secret).update(rawBody, "utf8").digest("hex"),
    };
}

test("Polar.sh & Lemon Squeezy webhooks sync workspace plan/tier and enforce MCP, blob, and seat quotas", async () => {
    const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "barocss-billing-53-"));
    const webhookSecret = "whsec_test_barocss_2026";
    const srv = await startOfficeServer({
        dataDir: tmpDir,
        storage: "sqlite",
        authMode: "accounts",
        port: 0,
        billing: {
            provider: "polar",
            webhookSecret,
            enforceQuotas: true,
            checkoutProUrl: "https://buy.polar.sh/barocss-pro",
            checkoutBusinessUrl: "https://buy.polar.sh/barocss-business",
            portalUrl: "https://polar.sh/barocss/portal",
            quotaOverrides: {
                free: {
                    maxMcpCallsPerMonth: 2,
                    maxBlobBytes: 64,
                    maxSeats: 1,
                },
                pro: {
                    maxMcpCallsPerMonth: 100,
                    maxBlobBytes: 1024 * 1024,
                    maxSeats: 15,
                },
            },
        },
    });
    try {
        // Register owner -> gets personal workspace (Free plan)
        const reg = await fetch(`${srv.url}/api/auth/register`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({
                email: "billing@barocss.com",
                password: "password1234",
                name: "Billing Owner",
            }),
        });
        assert.equal(reg.status, 201);
        const cookie = extractCookie(reg);
        const regData = (await reg.json()) as {workspaces: Array<{id: string; tier: string}>};
        const wsId = regData.workspaces.find(w => w.tier === "personal")!.id;

        // 1) Initial billing status is Free with checkout URL carrying workspace_id metadata
        const b0 = (await (
            await fetch(`${srv.url}/api/w/${wsId}/billing`, {headers: {cookie}})
        ).json()) as {
            subscription: {plan: string};
            limits: {maxMcpCallsPerMonth: number; maxBlobBytes: number; maxSeats: number};
            checkoutUrls: {pro: string};
            portalUrl: string;
        };
        assert.equal(b0.subscription.plan, "free");
        assert.equal(b0.limits.maxMcpCallsPerMonth, 2);
        assert.ok(b0.checkoutUrls.pro.includes(`workspace_id%5D=${encodeURIComponent(wsId)}`));
        assert.equal(b0.portalUrl, "https://polar.sh/barocss/portal");

        // 2) Seat quota (1) blocks invitations on Free plan -> 402
        const blockedInvite = await fetch(`${srv.url}/api/w/${wsId}/invitations`, {
            method: "POST",
            headers: {"content-type": "application/json", cookie},
            body: JSON.stringify({email: "colleague@barocss.com", role: "editor"}),
        });
        assert.equal(blockedInvite.status, 402);

        // 3) Blob quota (64 bytes) blocks 100-byte upload -> 402
        const blockedUpload = await fetch(`${srv.url}/api/w/${wsId}/assets?filename=big.txt`, {
            method: "POST",
            headers: {"content-type": "text/plain", cookie},
            body: "x".repeat(100),
        });
        assert.equal(blockedUpload.status, 402);

        // 4) MCP monthly quota (2 calls) allows 2 calls then blocks 3rd with 402 JSON-RPC -32002
        const callMcp = () =>
            fetch(`${srv.url}/api/w/${wsId}/api/mcp`, {
                method: "POST",
                headers: {"content-type": "application/json", cookie},
                body: JSON.stringify({jsonrpc: "2.0", id: 1, method: "tools/list"}),
            });
        assert.equal((await callMcp()).status, 200);
        assert.equal((await callMcp()).status, 200);
        const mcpBlocked = await callMcp();
        assert.equal(mcpBlocked.status, 402);
        const mcpBlockedJson = (await mcpBlocked.json()) as {error?: {code?: number}};
        assert.equal(mcpBlockedJson.error?.code, -32002);

        // 5) Invalid webhook signature is rejected with 401
        const badSig = await fetch(`${srv.url}/api/billing/webhook/polar`, {
            method: "POST",
            headers: {"content-type": "application/json", "webhook-signature": "v1,invalid"},
            body: JSON.stringify({type: "subscription.active", data: {}}),
        });
        assert.equal(badSig.status, 401);

        // 6) Valid Polar webhook upgrades workspace to Pro (Team tier) -> lifts quotas immediately!
        const polarBody = JSON.stringify({
            type: "subscription.active",
            data: {
                id: "sub_polar_123",
                customer_id: "cus_polar_456",
                status: "active",
                current_period_end: "2027-01-08T00:00:00.000Z",
                metadata: {workspace_id: wsId, plan: "pro"},
            },
        });
        const polarRes = await fetch(`${srv.url}/api/billing/webhook/polar`, {
            method: "POST",
            headers: {"content-type": "application/json", ...signPolar(polarBody, webhookSecret)},
            body: polarBody,
        });
        assert.equal(polarRes.status, 200);
        const polarResult = (await polarRes.json()) as {tier: string; subscription: {plan: string}};
        assert.equal(polarResult.subscription.plan, "pro");
        assert.equal(polarResult.tier, "team");
        assert.equal(srv.sqlite!.getWorkspace(wsId)?.tier, "team");

        // Now MCP, blob upload, and member invitation ALL succeed under Pro quota!
        assert.equal((await callMcp()).status, 200);
        assert.equal(
            (
                await fetch(`${srv.url}/api/w/${wsId}/assets?filename=big.txt`, {
                    method: "POST",
                    headers: {"content-type": "text/plain", cookie},
                    body: "x".repeat(100),
                })
            ).status,
            201,
        );
        assert.equal(
            (
                await fetch(`${srv.url}/api/w/${wsId}/invitations`, {
                    method: "POST",
                    headers: {"content-type": "application/json", cookie},
                    body: JSON.stringify({email: "colleague@barocss.com", role: "editor"}),
                })
            ).status,
            201,
        );

        // 7) Valid Lemon Squeezy cancellation webhook downgrades back to Free (Personal tier)
        const lsBody = JSON.stringify({
            meta: {
                event_name: "subscription_cancelled",
                custom_data: {workspace_id: wsId, plan: "pro"},
            },
            data: {
                id: "ls_sub_999",
                attributes: {
                    customer_id: 42,
                    status: "cancelled",
                    ends_at: "2027-01-08T00:00:00.000Z",
                },
            },
        });
        const lsRes = await fetch(`${srv.url}/api/billing/webhook/lemonsqueezy`, {
            method: "POST",
            headers: {"content-type": "application/json", ...signLemonSqueezy(lsBody, webhookSecret)},
            body: lsBody,
        });
        assert.equal(lsRes.status, 200);
        assert.equal(srv.sqlite!.getWorkspace(wsId)?.tier, "personal");
    } finally {
        await srv.close();
        fs.rmSync(tmpDir, {recursive: true, force: true});
    }
});
