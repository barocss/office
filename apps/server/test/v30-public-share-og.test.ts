import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import {startOfficeServer} from "../src/server.ts";
import {buildShareOgCardSvg, injectOpenGraphMeta} from "../src/share-og.ts";

function extractCookie(res: Response): string {
    return (res.headers.get("set-cookie") ?? "").split(";")[0] ?? "";
}

test("buildShareOgCardSvg and injectOpenGraphMeta produce valid 1200x630 OpenGraph SVG and meta tags", () => {
    const ogSvg = buildShareOgCardSvg({
        title: "Q4 Architecture & KPI <Live>",
        kind: "diagram",
        workspaceName: "BaroCSS Cloud",
        previewSvg: `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 600 320"><rect width="600" height="320" fill="#fff"/></svg>`,
        viewCount: 42,
    });
    assert.match(ogSvg, /width="1200" height="630"/);
    assert.match(ogSvg, /Q4 Architecture &amp; KPI &lt;Live&gt;/);
    assert.match(ogSvg, /DIAGRAM/);
    assert.match(ogSvg, /42 views/);

    const injected = injectOpenGraphMeta(
        "<html><head><title>Default</title></head><body></body></html>",
        {
            title: "Q4 Architecture",
            description: "Live preview",
            shareUrl: "https://app.barocss.com/share/sh_abc",
            ogImageUrl: "https://app.barocss.com/api/share/sh_abc/og.svg",
        },
    );
    assert.match(injected, /<title>Q4 Architecture — BaroCSS Office<\/title>/);
    assert.match(injected, /property="og:image" content="https:\/\/app\.barocss\.com\/api\/share\/sh_abc\/og\.svg"/);
    assert.match(injected, /name="twitter:card" content="summary_large_image"/);
});

test("public share links lifecycle: create, public JSON/OG SVG/HTML unfurl, expiration, policy block, and revocation", async () => {
    const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "barocss-share-54-"));
    const srv = await startOfficeServer({
        dataDir: tmpDir,
        storage: "sqlite",
        authMode: "accounts",
        port: 0,
    });
    try {
        // Register owner
        const reg = await fetch(`${srv.url}/api/auth/register`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({
                email: "share-owner@barocss.com",
                password: "password1234",
                name: "Share Owner",
            }),
        });
        assert.equal(reg.status, 201);
        const cookie = extractCookie(reg);
        const regBody = (await reg.json()) as {workspaces: Array<{id: string}>};
        const wsId = regBody.workspaces[0]!.id;

        // Seed a diagram unit via MCP so renderPreview() has real content
        const mcpRes = await fetch(`${srv.url}/api/w/${wsId}/api/mcp`, {
            method: "POST",
            headers: {"content-type": "application/json", cookie},
            body: JSON.stringify({
                jsonrpc: "2.0",
                id: 1,
                method: "tools/call",
                params: {
                    name: "office_invoke",
                    arguments: {
                        tool: "diagram_add_node",
                        arguments: {
                            unitId: "diag-arch",
                            label: "Cloudflare Edge + Fly.io",
                            shape: "rect",
                            x: 60,
                            y: 60,
                            w: 220,
                            h: 64,
                        },
                    },
                },
            }),
        });
        assert.equal(mcpRes.status, 200);

        // 1) Create public share link
        const createRes = await fetch(`${srv.url}/api/w/${wsId}/shares`, {
            method: "POST",
            headers: {"content-type": "application/json", cookie},
            body: JSON.stringify({
                unitId: "diag-arch",
                title: "Production Cloud Architecture",
                kind: "diagram",
                expiresInHours: 24,
            }),
        });
        assert.equal(createRes.status, 201);
        const created = (await createRes.json()) as {
            share: {id: string; token: string; unitId: string};
            shareUrl: string;
            ogImageUrl: string;
        };
        assert.match(created.share.token, /^sh_/);
        assert.equal(created.shareUrl, `/share/${created.share.token}`);

        // 2) Public JSON endpoint works WITHOUT cookie and increments view count
        const pubJsonRes = await fetch(`${srv.url}/api/share/${created.share.token}`);
        assert.equal(pubJsonRes.status, 200);
        const pubJson = (await pubJsonRes.json()) as {
            share: {title: string; viewCount: number; workspaceName: string};
            preview: {svg: string; kind: string};
        };
        assert.equal(pubJson.share.title, "Production Cloud Architecture");
        assert.equal(pubJson.share.viewCount, 1);
        assert.match(pubJson.preview.svg, /<svg/);

        // 3) Public OpenGraph SVG endpoint works WITHOUT cookie
        const ogRes = await fetch(`${srv.url}${created.ogImageUrl}`);
        assert.equal(ogRes.status, 200);
        assert.match(ogRes.headers.get("content-type") ?? "", /image\/svg\+xml/);
        const ogBody = await ogRes.text();
        assert.match(ogBody, /width="1200" height="630"/);
        assert.match(ogBody, /Production Cloud Architecture/);

        // 4) Public /share/:token HTML page contains OpenGraph + Twitter Card tags for unfurling
        const htmlRes = await fetch(`${srv.url}${created.shareUrl}`);
        assert.equal(htmlRes.status, 200);
        assert.match(htmlRes.headers.get("content-type") ?? "", /text\/html/);
        const htmlBody = await htmlRes.text();
        assert.match(htmlBody, /property="og:title" content="Production Cloud Architecture"/);
        assert.match(htmlBody, /property="og:image" content="http:\/\/127\.0\.0\.1:\d+\/api\/share\/sh_/);
        assert.match(htmlBody, /name="twitter:card" content="summary_large_image"/);

        // 5) Expired share link returns 410 Gone
        const expiredCreate = await fetch(`${srv.url}/api/w/${wsId}/shares`, {
            method: "POST",
            headers: {"content-type": "application/json", cookie},
            body: JSON.stringify({
                unitId: "diag-arch",
                title: "Expired Link",
                expiresAt: new Date(Date.now() - 60_000).toISOString(),
            }),
        });
        assert.equal(expiredCreate.status, 201);
        const expiredData = (await expiredCreate.json()) as {share: {token: string}};
        assert.equal((await fetch(`${srv.url}/api/share/${expiredData.share.token}`)).status, 410);

        // 6) Company policy allowExternalShare=false blocks public share access & creation
        srv.sqlite!.updateWorkspaceProfile(wsId, {policy: {allowExternalShare: false}});
        assert.equal((await fetch(`${srv.url}/api/share/${created.share.token}`)).status, 403);
        const blockedCreate = await fetch(`${srv.url}/api/w/${wsId}/shares`, {
            method: "POST",
            headers: {"content-type": "application/json", cookie},
            body: JSON.stringify({unitId: "diag-arch", title: "Blocked"}),
        });
        assert.equal(blockedCreate.status, 403);

        // Re-enable external share and revoke link -> 404
        srv.sqlite!.updateWorkspaceProfile(wsId, {policy: {allowExternalShare: true}});
        const revokeRes = await fetch(`${srv.url}/api/w/${wsId}/shares/${created.share.id}`, {
            method: "DELETE",
            headers: {cookie},
        });
        assert.equal(revokeRes.status, 200);
        assert.equal((await fetch(`${srv.url}/api/share/${created.share.token}`)).status, 404);
    } finally {
        await srv.close();
        fs.rmSync(tmpDir, {recursive: true, force: true});
    }
});
