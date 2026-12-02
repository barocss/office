# Stage 1: build workspace packages and production web app (full authenticated multi-workspace mode)
FROM node:24-slim AS builder
WORKDIR /app

COPY package.json package-lock.json tsconfig.base.json tsconfig.json ./
COPY scripts ./scripts
COPY packages ./packages
COPY apps ./apps

RUN npm ci \
    && npm run build \
    && VITE_APP_MODE=app npm run build:web \
    && npm prune --omit=dev

# Stage 2: clean slim runtime image
FROM node:24-slim AS runner
WORKDIR /app

ENV NODE_ENV=production \
    HOST=0.0.0.0 \
    PORT=5420 \
    OFFICE_STORAGE=sqlite \
    OFFICE_DATA_DIR=/data \
    OFFICE_AUTH_MODE=accounts \
    OFFICE_ALLOW_SIGNUP=1 \
    COOKIE_SECURE=0 \
    STATIC_DIR=/app/apps/web/dist

COPY --from=builder /app/package.json /app/package-lock.json ./
COPY --from=builder /app/node_modules ./node_modules

COPY --from=builder /app/packages/schemas/package.json ./packages/schemas/package.json
COPY --from=builder /app/packages/schemas/dist ./packages/schemas/dist
COPY --from=builder /app/packages/workspace-core/package.json ./packages/workspace-core/package.json
COPY --from=builder /app/packages/workspace-core/dist ./packages/workspace-core/dist
COPY --from=builder /app/packages/ai-harness/package.json ./packages/ai-harness/package.json
COPY --from=builder /app/packages/ai-harness/dist ./packages/ai-harness/dist
COPY --from=builder /app/packages/view-doc/package.json ./packages/view-doc/package.json
COPY --from=builder /app/packages/view-doc/dist ./packages/view-doc/dist
COPY --from=builder /app/packages/view-sheet/package.json ./packages/view-sheet/package.json
COPY --from=builder /app/packages/view-sheet/dist ./packages/view-sheet/dist
COPY --from=builder /app/packages/view-slide/package.json ./packages/view-slide/package.json
COPY --from=builder /app/packages/view-slide/dist ./packages/view-slide/dist
COPY --from=builder /app/packages/sdk/package.json ./packages/sdk/package.json
COPY --from=builder /app/packages/sdk/dist ./packages/sdk/dist
COPY --from=builder /app/packages/sdk/skills ./packages/sdk/skills

COPY --from=builder /app/apps/server/package.json ./apps/server/package.json
COPY --from=builder /app/apps/server/src ./apps/server/src
COPY --from=builder /app/apps/web/dist ./apps/web/dist

RUN mkdir -p /data

VOLUME ["/data"]
EXPOSE 5420

HEALTHCHECK --interval=30s --timeout=5s --start-period=15s --retries=3 \
  CMD node -e "fetch('http://127.0.0.1:5420/api/health').then((r) => process.exit(r.ok ? 0 : 1)).catch(() => process.exit(1))"

CMD ["sh", "-c", "exec node apps/server/src/main.ts --storage \"${OFFICE_STORAGE:-sqlite}\" --data-dir \"${OFFICE_DATA_DIR:-/data}\""]
