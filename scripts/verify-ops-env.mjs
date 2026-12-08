#!/usr/bin/env node
import fs from "node:fs";
import path from "node:path";
import {fileURLToPath} from "node:url";

export function parseEnvFileContent(content) {
    const out = {};
    for (const rawLine of content.split(/\r?\n/)) {
        const line = rawLine.trim();
        if (!line || line.startsWith("#")) continue;
        const eq = line.indexOf("=");
        if (eq <= 0) continue;
        const key = line.slice(0, eq).trim();
        let val = line.slice(eq + 1).trim();
        if (
            (val.startsWith('"') && val.endsWith('"')) ||
            (val.startsWith("'") && val.endsWith("'"))
        ) {
            val = val.slice(1, -1);
        }
        out[key] = val;
    }
    return out;
}

/**
 * Validates production & self-hosting environment variables for BaroCSS Office.
 * Returns `{ok, errors, warnings}`.
 */
export function validateOpsEnv(env = process.env) {
    const errors = [];
    const warnings = [];
    const isProd = (env.NODE_ENV ?? "").trim().toLowerCase() === "production";

    const storage = (env.OFFICE_STORAGE ?? env.BAROCSS_STORAGE ?? "sqlite").trim().toLowerCase();
    if (storage !== "sqlite" && storage !== "json") {
        errors.push(`OFFICE_STORAGE must be "sqlite" or "json" (got "${storage}")`);
    }
    if (isProd && storage !== "sqlite") {
        warnings.push('OFFICE_STORAGE is "json" in production; "sqlite" (WAL) is strongly recommended.');
    }

    const authMode = (env.OFFICE_AUTH_MODE ?? "auto").trim().toLowerCase();
    if (authMode !== "auto" && authMode !== "accounts" && authMode !== "none") {
        errors.push(`OFFICE_AUTH_MODE must be "accounts", "auto", or "none" (got "${authMode}")`);
    }
    if (isProd && authMode === "none") {
        errors.push('OFFICE_AUTH_MODE="none" is unsafe in NODE_ENV=production.');
    }

    if (isProd) {
        if (env.COOKIE_SECURE !== "1") {
            errors.push("COOKIE_SECURE=1 is required when NODE_ENV=production behind HTTPS.");
        }
        if (env.TRUST_PROXY !== "1") {
            warnings.push(
                "TRUST_PROXY=1 is not set. Enable TRUST_PROXY=1 when running behind Fly.io, Cloudflare, Caddy, or Nginx for accurate IP rate limiting.",
            );
        }
        if (!env.CORS_ALLOWED_ORIGINS?.trim()) {
            warnings.push(
                "CORS_ALLOWED_ORIGINS is empty in production. Set your exact app origin(s) to enable strict CORS & CSRF origin enforcement.",
            );
        }
    }

    const blobMode = (env.BLOB_STORAGE ?? "local").trim().toLowerCase();
    if (blobMode !== "local" && blobMode !== "s3" && blobMode !== "r2") {
        errors.push(`BLOB_STORAGE must be "local", "s3", or "r2" (got "${blobMode}")`);
    }
    if (blobMode === "s3" || blobMode === "r2") {
        if (!env.S3_BUCKET?.trim()) errors.push(`BLOB_STORAGE=${blobMode} requires S3_BUCKET.`);
        if (!env.S3_ACCESS_KEY_ID?.trim()) errors.push(`BLOB_STORAGE=${blobMode} requires S3_ACCESS_KEY_ID.`);
        if (!env.S3_SECRET_ACCESS_KEY?.trim()) {
            errors.push(`BLOB_STORAGE=${blobMode} requires S3_SECRET_ACCESS_KEY.`);
        }
        if (blobMode === "r2" && !env.S3_ENDPOINT?.trim()) {
            errors.push("BLOB_STORAGE=r2 requires S3_ENDPOINT (https://<account-id>.r2.cloudflarestorage.com).");
        }
    }

    // OAuth pair checks
    const hasGoogleId = Boolean(env.OAUTH_GOOGLE_CLIENT_ID?.trim());
    const hasGoogleSecret = Boolean(env.OAUTH_GOOGLE_CLIENT_SECRET?.trim());
    if (hasGoogleId !== hasGoogleSecret) {
        errors.push("Both OAUTH_GOOGLE_CLIENT_ID and OAUTH_GOOGLE_CLIENT_SECRET must be set together.");
    }
    const hasGhId = Boolean(env.OAUTH_GITHUB_CLIENT_ID?.trim());
    const hasGhSecret = Boolean(env.OAUTH_GITHUB_CLIENT_SECRET?.trim());
    if (hasGhId !== hasGhSecret) {
        errors.push("Both OAUTH_GITHUB_CLIENT_ID and OAUTH_GITHUB_CLIENT_SECRET must be set together.");
    }
    if ((hasGoogleId || hasGhId) && isProd && !env.PUBLIC_BASE_URL?.trim()) {
        warnings.push("PUBLIC_BASE_URL is recommended in production for deterministic OAuth callback URLs.");
    }

    // Billing checks
    const billingProvider = (env.BILLING_PROVIDER ?? "none").trim().toLowerCase();
    if (billingProvider !== "none" && billingProvider !== "polar" && billingProvider !== "lemonsqueezy") {
        errors.push(`BILLING_PROVIDER must be "none", "polar", or "lemonsqueezy" (got "${billingProvider}")`);
    }
    if ((billingProvider === "polar" || billingProvider === "lemonsqueezy") && !env.BILLING_WEBHOOK_SECRET?.trim()) {
        errors.push(`BILLING_PROVIDER=${billingProvider} requires BILLING_WEBHOOK_SECRET for HMAC verification.`);
    }

    return {
        ok: errors.length === 0,
        errors,
        warnings,
    };
}

const isDirectEntry =
    typeof process.argv[1] === "string" &&
    path.resolve(process.argv[1]) === path.resolve(fileURLToPath(import.meta.url));

if (isDirectEntry) {
    let targetEnv = {...process.env};
    const envFileIdx = process.argv.indexOf("--env-file");
    if (envFileIdx !== -1 && process.argv[envFileIdx + 1]) {
        const filePath = path.resolve(process.argv[envFileIdx + 1]);
        const parsed = parseEnvFileContent(fs.readFileSync(filePath, "utf8"));
        targetEnv = {...parsed, ...targetEnv};
    }
    const result = validateOpsEnv(targetEnv);
    for (const w of result.warnings) {
        console.warn(`[ops:preflight] WARN: ${w}`);
    }
    for (const e of result.errors) {
        console.error(`[ops:preflight] ERROR: ${e}`);
    }
    if (result.ok) {
        console.log(
            `[ops:preflight] PASS (${result.warnings.length} warning${result.warnings.length === 1 ? "" : "s"})`,
        );
        process.exit(0);
    } else {
        console.error(`[ops:preflight] FAILED with ${result.errors.length} error(s)`);
        process.exit(1);
    }
}
