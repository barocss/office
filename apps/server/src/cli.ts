import path from "node:path";
import {fileURLToPath} from "node:url";
import {startOfficeServer} from "./server.ts";
import type {AuthMode} from "./server.ts";
import type {BlobStorageMode} from "./adapters/s3-blob-store.ts";
import {resolveBlobStorageMode} from "./adapters/s3-blob-store.ts";
import type {StorageMode} from "./sqlite-store.ts";

export interface ParsedServerCliOptions {
    host: string;
    port: number;
    dataDir: string;
    staticDir: string | null;
    storage: StorageMode;
    blobStorageMode: BlobStorageMode;
    authMode: AuthMode;
    allowSignup: boolean;
    cookieSecure: boolean;
    trustProxy: boolean;
    corsAllowedOrigins: string[];
}

export function parseServerCliArgs(
    argv: string[] = process.argv.slice(2),
    env: NodeJS.ProcessEnv = process.env,
    cwd: string = process.cwd(),
): ParsedServerCliOptions {
    let host = env.HOST ?? "127.0.0.1";
    let port = Number(env.PORT ?? "5420");
    const envDataDir = env.OFFICE_DATA_DIR ?? env.DOC_OFFICE_DATA_DIR;
    let dataDir = envDataDir
        ? path.resolve(envDataDir)
        : path.resolve(cwd, ".doc-office-data");
    let staticDir = env.STATIC_DIR ? path.resolve(env.STATIC_DIR) : null;
    let storageRaw: string | undefined = env.OFFICE_STORAGE ?? env.BAROCSS_STORAGE;
    let authModeRaw: string | undefined = env.OFFICE_AUTH_MODE;
    const allowSignup = env.OFFICE_ALLOW_SIGNUP !== "0";
    const cookieSecure = env.COOKIE_SECURE === "1";
    const trustProxy = env.TRUST_PROXY === "1";
    const corsAllowedOrigins = (env.CORS_ALLOWED_ORIGINS ?? "")
        .split(",")
        .map(s => s.trim())
        .filter(Boolean);

    for (let i = 0; i < argv.length; i++) {
        const arg = argv[i];
        if (arg === "--storage" && i + 1 < argv.length) {
            storageRaw = argv[++i];
        } else if (arg.startsWith("--storage=")) {
            storageRaw = arg.slice("--storage=".length);
        } else if (arg === "--auth-mode" && i + 1 < argv.length) {
            authModeRaw = argv[++i];
        } else if (arg.startsWith("--auth-mode=")) {
            authModeRaw = arg.slice("--auth-mode=".length);
        } else if (arg === "--port" && i + 1 < argv.length) {
            port = Number(argv[++i]);
        } else if (arg.startsWith("--port=")) {
            port = Number(arg.slice("--port=".length));
        } else if (arg === "--host" && i + 1 < argv.length) {
            host = argv[++i];
        } else if (arg.startsWith("--host=")) {
            host = arg.slice("--host=".length);
        } else if (arg === "--data-dir" && i + 1 < argv.length) {
            dataDir = path.resolve(cwd, argv[++i]);
        } else if (arg.startsWith("--data-dir=")) {
            dataDir = path.resolve(cwd, arg.slice("--data-dir=".length));
        } else if (arg === "--static-dir" && i + 1 < argv.length) {
            staticDir = path.resolve(cwd, argv[++i]);
        } else if (arg.startsWith("--static-dir=")) {
            staticDir = path.resolve(cwd, arg.slice("--static-dir=".length));
        }
    }

    const normalized = (storageRaw ?? "json").trim().toLowerCase();
    if (normalized !== "json" && normalized !== "sqlite") {
        throw new Error(`Invalid --storage value "${storageRaw}": expected "json" or "sqlite"`);
    }

    const normalizedAuthMode = (authModeRaw ?? "auto").trim().toLowerCase();
    if (normalizedAuthMode !== "auto" && normalizedAuthMode !== "accounts" && normalizedAuthMode !== "none") {
        throw new Error(`Invalid --auth-mode value "${authModeRaw}": expected "auto", "accounts", or "none"`);
    }

    const blobStorageMode = resolveBlobStorageMode(env.BLOB_STORAGE);

    return {
        host,
        port,
        dataDir,
        staticDir,
        storage: normalized,
        blobStorageMode,
        authMode: normalizedAuthMode,
        allowSignup,
        cookieSecure,
        trustProxy,
        corsAllowedOrigins,
    };
}

export async function runServerCli(
    argv: string[] = process.argv.slice(2),
    env: NodeJS.ProcessEnv = process.env,
    cwd: string = process.cwd(),
): Promise<void> {
    const opts = parseServerCliArgs(argv, env, cwd);
    const handle = await startOfficeServer(opts);
    console.log(
        `[doc-office/server] listening on ${handle.url} (storage: ${handle.storage}, blobs: ${handle.blobStorage}, authMode: ${opts.authMode}, data: ${opts.dataDir}${opts.staticDir ? `, web: ${opts.staticDir}` : ""})`,
    );

    let shuttingDown = false;
    const shutdown = async () => {
        if (shuttingDown) return;
        shuttingDown = true;
        try {
            await handle.close();
        } finally {
            process.exit(0);
        }
    };
    process.on("SIGINT", shutdown);
    process.on("SIGTERM", shutdown);
}

const isDirectEntry =
    typeof process.argv[1] === "string" &&
    path.resolve(process.argv[1]) === path.resolve(fileURLToPath(import.meta.url));

if (isDirectEntry) {
    await runServerCli();
}
