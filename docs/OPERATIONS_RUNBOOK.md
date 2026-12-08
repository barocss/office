# BaroCSS Office — Production Operations, Backup & Security Runbook (v3.0.0)

This runbook covers day-2 operations for both **Self-Hosted (Docker Compose)** and **Cloud SaaS (Fly.io + Cloudflare R2 + Litestream)** deployments of BaroCSS Office.

---

## 1. Environment Variable Preflight & Validation

Run the built-in zero-dependency preflight check before every production deployment or env change:

```bash
npm run ops:preflight
# Or against a specific env file:
node scripts/verify-ops-env.mjs --env-file .env
```

### Core Production Variables

| Variable | Recommended Production Value | Purpose |
| --- | --- | --- |
| `NODE_ENV` | `production` | Enables production checks & preflight strictness |
| `OFFICE_STORAGE` | `sqlite` | Node 24 built-in `node:sqlite` WAL database (`office.sqlite`) |
| `OFFICE_DATA_DIR` | `/data` | Persistent volume mount for SQLite DB, WAL, and local blobs |
| `OFFICE_AUTH_MODE` | `accounts` | Enforces session auth & per-workspace RBAC (`owner/admin/editor/viewer`) |
| `OFFICE_ALLOW_SIGNUP` | `1` (SaaS) / `0` (Private Team) | Set to `0` after initial admin creation for invite-only self-hosting |
| `COOKIE_SECURE` | `1` | Requires HTTPS for `barocss_session` cookie |
| `TRUST_PROXY` | `1` | Trusts `fly-client-ip` / `cf-connecting-ip` / `x-forwarded-for` / `x-forwarded-proto` behind TLS proxy |
| `CORS_ALLOWED_ORIGINS` | `https://app.barocss.com` | Strict CORS allowlist + mutating-request Origin CSRF guard |
| `RATE_LIMIT_AUTH_PER_MIN` | `30` | Per-IP sliding-window limit for `/api/auth/*` |
| `RATE_LIMIT_MCP_PER_MIN` | `120` | Per-token / per-IP sliding-window limit for `/api/mcp` |
| `BLOB_STORAGE` | `r2` (Cloud) / `local` (Self-host) | Binary attachment backend (`local`, `r2`, or `s3`) |
| `S3_BUCKET`, `S3_ENDPOINT`, `S3_ACCESS_KEY_ID`, `S3_SECRET_ACCESS_KEY` | Required when `BLOB_STORAGE=r2\|s3` | Zero-dependency SigV4 object storage credentials |
| `PUBLIC_BASE_URL` | `https://app.barocss.com` | Canonical origin for OAuth callbacks, invite links, and OG cards |
| `OAUTH_GOOGLE_CLIENT_ID` / `SECRET` | Optional | Enables **Continue with Google** OAuth 2.0 sign-in |
| `OAUTH_GITHUB_CLIENT_ID` / `SECRET` | Optional | Enables **Continue with GitHub** OAuth 2.0 sign-in |
| `RESEND_API_KEY` / `EMAIL_FROM` | Optional (falls back to console) | Transactional emails (verification, password reset, workspace invites) |
| `BILLING_PROVIDER` | `polar` / `lemonsqueezy` / `none` | Merchant of Record webhook provider |
| `BILLING_WEBHOOK_SECRET` | Required when `BILLING_PROVIDER!=none` | HMAC-SHA256 webhook signature verification secret |
| `BILLING_ENFORCE_QUOTAS` | `1` (Cloud) / `0` (Self-host) | Enforces plan quotas (units, blob bytes, monthly MCP calls, seats) |

---

## 2. Backup & Point-in-Time Recovery (SQLite WAL + Blobs)

### 2.1 Zero-Downtime Online SQLite Hot Backup (Docker Compose)

Never copy `office.sqlite` with plain `cp` while the server is writing in WAL mode. Always use SQLite's transactional `VACUUM INTO` snapshot:

```bash
mkdir -p ./backups
STAMP=$(date +%Y%m%d-%H%M%S)

# 1. Create consistent transactional snapshot inside container
docker compose exec -T barocss-office node --input-type=module -e '
  import fs from "node:fs";
  import { DatabaseSync } from "node:sqlite";
  fs.rmSync("/data/office-backup.sqlite", { force: true });
  const db = new DatabaseSync("/data/office.sqlite");
  db.prepare("VACUUM INTO ?").run("/data/office-backup.sqlite");
  db.close();
'

# 2. Copy snapshot + local blobs (if BLOB_STORAGE=local) off the host
docker compose cp barocss-office:/data/office-backup.sqlite "./backups/office-${STAMP}.sqlite"
docker compose exec -T barocss-office tar -czf - -C /data blobs > "./backups/blobs-${STAMP}.tar.gz"
```

### 2.2 Continuous WAL Replication (Fly.io + Litestream + Cloudflare R2)

`litestream.yml` replicates WAL frames continuously to Cloudflare R2 every few seconds (RPO < 5s):

```bash
# Restore latest point-in-time DB from R2 onto a fresh volume
litestream restore -config /app/litestream.yml -o /data/office.sqlite /data/office.sqlite

# Restore to a specific timestamp (PITR)
litestream restore -config /app/litestream.yml -timestamp 2026-12-08T09:00:00Z -o /data/office.sqlite /data/office.sqlite
```

### 2.3 Verified Restore Drill (Docker Compose)

```bash
docker compose stop barocss-office

# Remove stale WAL/SHM sidecars before swapping the primary DB file
docker compose run --rm -v "$(pwd)/backups:/backups" --entrypoint sh barocss-office -c '
  rm -f /data/office.sqlite-wal /data/office.sqlite-shm &&
  cp /backups/office-20261208-090000.sqlite /data/office.sqlite &&
  tar -xzf /backups/blobs-20261208-090000.tar.gz -C /data
'

docker compose start barocss-office
curl -fsS http://127.0.0.1:5420/api/health
```

---

## 3. Schema Migrations & Zero-Downtime Upgrades

BaroCSS Office applies idempotent forward-only migrations automatically on startup and records them in `schema_migrations`:

| Version | Migration Name | Tables / Columns Added |
| --- | --- | --- |
| `1` | `v1_core_workspace_and_kv` | `workspaces`, `kv_blobs` |
| `2` | `v2_workspace_tiers_and_audit` | `workspaces.tier`, `workspaces.profile_json`, `audit_logs` |
| `3` | `v3_self_hosting_auth_memberships_acl` | `users`, `auth_identities`, `sessions`, `workspace_members`, `invitations`, `agent_tokens`, `unit_acl` |
| `4` | `v4_public_share_links` | `share_links` |
| `5` | `v5_oauth_identities_and_auth_tokens` | `users.email_verified_at`, `auth_tokens` |
| `6` | `v6_billing_subscriptions_and_usage` | `workspace_subscriptions`, `workspace_usage_monthly` |

### Safe Upgrade Procedure

1. Take an online backup (`VACUUM INTO` or confirm Litestream sync lag < 5s).
2. Run `npm run ops:preflight` to verify any newly added env vars.
3. Deploy the new image (`docker compose pull && docker compose up -d` or `fly deploy`).
   - On `SIGTERM`, the server drains active SSE connections, executes `PRAGMA wal_checkpoint(TRUNCATE)`, and closes SQLite cleanly.
4. Verify `GET /api/health` returns `ok: true`, expected `storage`, `blobStorage`, `trustProxy`, and `corsRestricted`.

---

## 4. HTTPS Reverse Proxy & Security Checklist

### Caddy (Recommended Zero-Config TLS)

```caddyfile
app.barocss.com {
    reverse_proxy barocss-office:5420 {
        flush_interval -1
    }
}
```

### Nginx (SSE-Safe Configuration)

```nginx
server {
    listen 443 ssl http2;
    server_name app.barocss.com;

    client_max_body_size 20m;

    location / {
        proxy_pass http://127.0.0.1:5420;
        proxy_http_version 1.1;
        proxy_set_header Host $host;
        proxy_set_header X-Real-IP $remote_addr;
        proxy_set_header X-Forwarded-For $proxy_add_x_forwarded_for;
        proxy_set_header X-Forwarded-Proto $scheme;

        # Critical for real-time DocHub / Sheet SSE sync streams
        proxy_buffering off;
        proxy_cache off;
        proxy_read_timeout 3600s;
    }
}
```

### Production Security Verification Checklist

- [ ] `COOKIE_SECURE=1` and `TRUST_PROXY=1` enabled behind HTTPS reverse proxy
- [ ] `CORS_ALLOWED_ORIGINS` set to exact production origin(s) (never `*` in SaaS mode)
- [ ] `/api/health` returns `trustProxy: true` and `corsRestricted: true`
- [ ] Response headers include `X-Content-Type-Options: nosniff`, `X-Frame-Options: SAMEORIGIN`, `Strict-Transport-Security`
- [ ] Brute-force test against `/api/auth/login` returns `429 Too Many Requests` with `Retry-After`
- [ ] Webhook signature verification secret (`BILLING_WEBHOOK_SECRET`) set if billing is enabled
- [ ] Regular restore drill verified against isolated staging container

---

## 5. Incident & Compliance Playbook

- **Compromised AI Agent Token**: Revoke immediately via **Workspace Settings → Members & AI → Agent Tokens** or `DELETE /api/w/:wsId/agent-tokens/:id`. Effective immediately (checked on every request).
- **Accidental Public Share Exposure**: Revoke via Share popover or `DELETE /api/w/:wsId/shares/:id`, or toggle `allowExternalShare=false` in Company Governance to disable all external links workspace-wide instantly.
- **GDPR Data Portability / Erasure Request**: Users can self-serve in **Workspace Settings → Account & Privacy** (`GET /api/auth/account/export` and `DELETE /api/auth/account` with password confirmation). Solo workspaces are purged atomically while shared team workspaces remain intact for remaining members.
- **Health Monitoring**: Poll `GET /api/health` every 15s (configured in `fly.toml`). Alert on non-200 status or unexpected `uptimeSeconds` resets.
