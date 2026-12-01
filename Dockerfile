FROM node:24-slim AS builder
WORKDIR /app

COPY package.json package-lock.json tsconfig.base.json tsconfig.json ./
COPY scripts ./scripts
COPY packages ./packages
COPY apps ./apps

RUN npm ci && npm run build && npm run build:web

FROM node:24-slim AS runtime
WORKDIR /app

ENV NODE_ENV=production \
    HOST=0.0.0.0 \
    PORT=5420 \
    DOC_OFFICE_DATA_DIR=/data \
    STATIC_DIR=/app/apps/web/dist

COPY --from=builder /app/package.json /app/package-lock.json ./
COPY --from=builder /app/node_modules ./node_modules
COPY --from=builder /app/packages ./packages
COPY --from=builder /app/apps/server ./apps/server
COPY --from=builder /app/apps/web/dist ./apps/web/dist

VOLUME ["/data"]
EXPOSE 5420

CMD ["node", "apps/server/src/main.ts"]
