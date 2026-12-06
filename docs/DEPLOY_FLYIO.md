# Deploying BaroCSS Office Cloud SaaS on Fly.io

This guide walks through deploying `barocss/office` (`apps/server` + `apps/web` in `VITE_APP_MODE=app`) to **Fly.io** with a persistent NVMe volume for Node 24 `node:sqlite` WAL and long-lived SSE CRDT sync streams.

---

## 1. Prerequisites

Install `flyctl` on macOS:

```bash
brew install flyctl
fly auth login
```

---

## 2. First-Time Provisioning (Tokyo `nrt` Region)

From the repository root (`/Users/user/github/barocss/office`):

```bash
# 1. Create the Fly.io app (change the name in fly.toml if "barocss-office" is taken)
fly apps create barocss-office

# 2. Provision a 10GB persistent NVMe volume in Tokyo (nrt) for SQLite WAL & local blobs
fly volumes create office_data --region nrt --size 10 --app barocss-office

# 3. (Optional) Configure an admin API key for headless automation
fly secrets set OFFICE_API_KEY="$(openssl rand -hex 32)" --app barocss-office

# 4. Build remotely on Fly.io builders and deploy
fly deploy --remote-only
```

Verify health after deploy:

```bash
fly status --app barocss-office
curl -sS https://barocss-office.fly.dev/api/health
```

> **First Admin Account**: With `OFFICE_ALLOW_SIGNUP = "1"`, the first user who registers at `https://barocss-office.fly.dev` becomes the Workspace Admin. If you want invite-only access afterwards, set `OFFICE_ALLOW_SIGNUP = "0"` in `fly.toml` (or via `fly secrets set OFFICE_ALLOW_SIGNUP=0`).

---

## 3. Custom Domain (`app.office.barocss.com`)

```bash
fly certs create app.office.barocss.com --app barocss-office
fly certs show app.office.barocss.com --app barocss-office
```

Add the `A` / `AAAA` (or `CNAME` to `barocss-office.fly.dev`) DNS records in Cloudflare (DNS-only first for ACME validation, then optionally Proxied).

---

## 4. Automated CI/CD via GitHub Actions

Generate a scoped deploy token and save it as a GitHub repository/environment secret named `FLY_API_TOKEN`:

```bash
fly tokens create deploy -x 999999h --app barocss-office
```

Then either:
- Run **Actions → Deploy SaaS App (Fly.io) → Run workflow**, or
- Push a release tag matching `saas-v*` (e.g., `git tag saas-v3.0.0 && git push origin saas-v3.0.0`).

---

## 5. Continuous SQLite WAL Backup to Cloudflare R2 (Litestream)

`litestream.yml` is included for 5-second incremental WAL replication to Cloudflare R2 (zero egress fees):

1. Create an R2 bucket (e.g., `barocss-office-backups`) and an R2 S3 API token.
2. Set Fly.io secrets:
   ```bash
   fly secrets set \
     LITESTREAM_REPLICA_URL="s3://barocss-office-backups.<account-id>.r2.cloudflarestorage.com/office.db" \
     LITESTREAM_ACCESS_KEY_ID="<r2-access-key>" \
     LITESTREAM_SECRET_ACCESS_KEY="<r2-secret-key>" \
     --app barocss-office
   ```
3. For zero-downtime restarts, `apps/server` runs `PRAGMA wal_checkpoint(TRUNCATE)` and closes active SSE streams cleanly upon `SIGTERM`.

---

## 6. Architecture Notes

- **Why `auto_stop_machines = "off"` & `min_machines_running = 1`?**
  BaroCSS Office uses persistent SSE sync streams and single-writer local SQLite WAL on the `/data` NVMe mount. Keeping 1 machine warm eliminates cold starts and guarantees uninterrupted CRDT collaboration.
- **Estimated Monthly Cost**:
  - Fly.io `shared-cpu-1x` (1GB RAM) + 10GB volume: **~$7–$9 / month**
  - Marketing site (`office.barocss.com`) on Cloudflare Pages: **$0 / month**
  - Cloudflare R2 (10GB free tier): **$0 / month**
