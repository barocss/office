import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import {parseServerCliArgs} from "../src/cli.ts";
import {startOfficeServer} from "../src/server.ts";

test("Fly.io deployment readiness: OFFICE_* env vars, /api/health uptimeSeconds, and clean SQLite WAL close", async () => {
    const parsed = parseServerCliArgs([], {
        HOST: "0.0.0.0",
        PORT: "5420",
        OFFICE_STORAGE: "sqlite",
        OFFICE_DATA_DIR: "/data",
        OFFICE_AUTH_MODE: "accounts",
        OFFICE_ALLOW_SIGNUP: "1",
        COOKIE_SECURE: "1",
    });
    assert.equal(parsed.host, "0.0.0.0");
    assert.equal(parsed.port, 5420);
    assert.equal(parsed.storage, "sqlite");
    assert.equal(parsed.dataDir, path.resolve("/data"));
    assert.equal(parsed.authMode, "accounts");
    assert.equal(parsed.allowSignup, true);
    assert.equal(parsed.cookieSecure, true);

    const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "barocss-fly-ready-"));
    const handle = await startOfficeServer({
        host: "127.0.0.1",
        port: 0,
        dataDir: tmpDir,
        storage: "sqlite",
        authMode: "accounts",
        cookieSecure: true,
    });
    try {
        const res = await fetch(`${handle.url}/api/health`);
        assert.equal(res.status, 200);
        const body = (await res.json()) as {
            ok: boolean;
            storage: string;
            authMode: string;
            accountsActive: boolean;
            uptimeSeconds: number;
        };
        assert.equal(body.ok, true);
        assert.equal(body.storage, "sqlite");
        assert.equal(body.authMode, "accounts");
        assert.equal(body.accountsActive, true);
        assert.equal(typeof body.uptimeSeconds, "number");
        assert.ok(body.uptimeSeconds >= 0);
    } finally {
        await handle.close();
        fs.rmSync(tmpDir, {recursive: true, force: true});
    }
});
