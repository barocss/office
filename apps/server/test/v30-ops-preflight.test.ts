import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import {parseEnvFileContent, validateOpsEnv} from "../../../scripts/verify-ops-env.mjs";

test("ops:preflight validates production SaaS env variables and catches misconfigurations", () => {
    // Valid full Cloud SaaS config passes with 0 errors and 0 warnings
    const good = validateOpsEnv({
        NODE_ENV: "production",
        OFFICE_STORAGE: "sqlite",
        OFFICE_AUTH_MODE: "accounts",
        COOKIE_SECURE: "1",
        TRUST_PROXY: "1",
        CORS_ALLOWED_ORIGINS: "https://app.barocss.com",
        PUBLIC_BASE_URL: "https://app.barocss.com",
        BLOB_STORAGE: "r2",
        S3_BUCKET: "barocss-office-blobs",
        S3_ENDPOINT: "https://acct.r2.cloudflarestorage.com",
        S3_ACCESS_KEY_ID: "key",
        S3_SECRET_ACCESS_KEY: "secret",
        OAUTH_GOOGLE_CLIENT_ID: "gid",
        OAUTH_GOOGLE_CLIENT_SECRET: "gsec",
        BILLING_PROVIDER: "polar",
        BILLING_WEBHOOK_SECRET: "whsec_123",
    });
    assert.equal(good.ok, true);
    assert.deepEqual(good.errors, []);
    assert.deepEqual(good.warnings, []);

    // Misconfigured production env catches COOKIE_SECURE, R2 endpoint, partial OAuth, missing billing secret
    const bad = validateOpsEnv({
        NODE_ENV: "production",
        OFFICE_STORAGE: "sqlite",
        OFFICE_AUTH_MODE: "none",
        COOKIE_SECURE: "0",
        BLOB_STORAGE: "r2",
        S3_BUCKET: "b",
        OAUTH_GITHUB_CLIENT_ID: "only-id",
        BILLING_PROVIDER: "polar",
    });
    assert.equal(bad.ok, false);
    assert.ok(bad.errors.some(e => e.includes("OFFICE_AUTH_MODE")));
    assert.ok(bad.errors.some(e => e.includes("COOKIE_SECURE")));
    assert.ok(bad.errors.some(e => e.includes("S3_ENDPOINT")));
    assert.ok(bad.errors.some(e => e.includes("OAUTH_GITHUB_CLIENT_SECRET")));
    assert.ok(bad.errors.some(e => e.includes("BILLING_WEBHOOK_SECRET")));
});

test("parseEnvFileContent parses .env.example cleanly and docs/OPERATIONS_RUNBOOK.md exists", () => {
    const repoRoot = path.resolve(import.meta.dirname, "../../..");
    const envExample = fs.readFileSync(path.join(repoRoot, ".env.example"), "utf8");
    const parsed = parseEnvFileContent(envExample);
    assert.equal(parsed.OFFICE_STORAGE, "sqlite");
    assert.equal(parsed.BLOB_STORAGE, "local");

    const runbook = fs.readFileSync(path.join(repoRoot, "docs/OPERATIONS_RUNBOOK.md"), "utf8");
    assert.match(runbook, /VACUUM INTO/);
    assert.match(runbook, /TRUST_PROXY/);
    assert.match(runbook, /GDPR/);
});
