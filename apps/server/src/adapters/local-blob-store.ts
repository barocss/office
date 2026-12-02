import crypto from "node:crypto";
import fs from "node:fs/promises";
import path from "node:path";
import type {BlobStorageAdapter} from "./types.ts";

export const DEFAULT_MAX_BLOB_BYTES = 15 * 1024 * 1024;

export const ALLOWED_BLOB_CONTENT_TYPES: ReadonlySet<string> = new Set([
    "image/png",
    "image/jpeg",
    "image/webp",
    "image/gif",
    "image/svg+xml",
    "application/pdf",
    "text/plain",
    "text/csv",
    "application/json",
    "application/octet-stream",
]);

const SAFE_SEGMENT_RE = /^[a-zA-Z0-9._-]+$/;
const SAFE_EXT_RE = /^\.[a-zA-Z0-9]{1,10}$/;

function assertSafeSegment(label: string, value: string): string {
    if (
        typeof value !== "string" ||
        value.length === 0 ||
        value === "." ||
        value === ".." ||
        value.includes("..") ||
        !SAFE_SEGMENT_RE.test(value)
    ) {
        throw new Error(`Invalid ${label}: "${String(value)}"`);
    }
    return value;
}

function normalizeContentType(contentType: string): string {
    if (typeof contentType !== "string") return "";
    const base = contentType.split(";")[0] ?? "";
    return base.trim().toLowerCase();
}

function sanitizeOptionalFilename(filename?: string): string | undefined {
    if (typeof filename !== "string") return undefined;
    const trimmed = path.basename(filename.trim());
    if (!trimmed) return undefined;
    return trimmed.slice(0, 200);
}

function extractSafeExtension(filename?: string): string {
    if (!filename) return "";
    const ext = path.extname(filename).toLowerCase();
    return SAFE_EXT_RE.test(ext) ? ext : "";
}

interface StoredBlobMetadata {
    key: string;
    workspaceId: string;
    contentType: string;
    size: number;
    filename?: string;
    createdAt: string;
}

interface MemoryBlobEntry {
    bytes: Uint8Array;
    meta: StoredBlobMetadata;
}

export interface LocalBlobStorageOptions {
    maxBytes?: number;
    allowedContentTypes?: ReadonlySet<string> | Iterable<string>;
}

/**
 * Zero-dependency filesystem (or in-memory when `dataDir === null`) binary blob store
 * implementing `BlobStorageAdapter`.
 */
export class LocalBlobStorageAdapter implements BlobStorageAdapter {
    readonly rootDir: string | null;
    private readonly maxBytes: number;
    private readonly allowedContentTypes: ReadonlySet<string>;
    private readonly memoryStore: Map<string, Map<string, MemoryBlobEntry>> | null;

    constructor(dataDir: string | null = null, options: LocalBlobStorageOptions = {}) {
        this.rootDir = dataDir ? path.resolve(dataDir, "blobs") : null;
        this.maxBytes =
            typeof options.maxBytes === "number" && Number.isFinite(options.maxBytes) && options.maxBytes > 0
                ? Math.floor(options.maxBytes)
                : DEFAULT_MAX_BLOB_BYTES;
        this.allowedContentTypes = options.allowedContentTypes
            ? new Set(Array.from(options.allowedContentTypes, ct => normalizeContentType(ct)))
            : ALLOWED_BLOB_CONTENT_TYPES;
        this.memoryStore = this.rootDir === null ? new Map() : null;
    }

    private resolvePaths(workspaceId: string, key: string): {
        workspaceDir: string;
        binPath: string;
        metaPath: string;
    } {
        if (!this.rootDir) {
            throw new Error("LocalBlobStorageAdapter is running in memory mode");
        }
        const safeWs = assertSafeSegment("workspaceId", workspaceId);
        const safeKey = assertSafeSegment("key", key);
        const workspaceDir = path.resolve(this.rootDir, safeWs);
        const rootPrefix = this.rootDir.endsWith(path.sep) ? this.rootDir : `${this.rootDir}${path.sep}`;
        if (!workspaceDir.startsWith(rootPrefix)) {
            throw new Error(`Invalid workspaceId path resolution: "${workspaceId}"`);
        }
        const binPath = path.resolve(workspaceDir, `${safeKey}.bin`);
        const metaPath = path.resolve(workspaceDir, `${safeKey}.json`);
        const wsPrefix = workspaceDir.endsWith(path.sep) ? workspaceDir : `${workspaceDir}${path.sep}`;
        if (!binPath.startsWith(wsPrefix) || !metaPath.startsWith(wsPrefix)) {
            throw new Error(`Invalid key path resolution: "${key}"`);
        }
        return {workspaceDir, binPath, metaPath};
    }

    async put(
        workspaceId: string,
        bytes: Uint8Array,
        contentType: string,
        filename?: string,
    ): Promise<{key: string; size: number; contentType: string}> {
        const safeWs = assertSafeSegment("workspaceId", workspaceId);
        if (!(bytes instanceof Uint8Array)) {
            throw new Error("Blob payload must be a Uint8Array");
        }
        if (bytes.byteLength > this.maxBytes) {
            throw new Error(
                `Blob size (${bytes.byteLength} bytes) exceeds maximum allowed size (${this.maxBytes} bytes)`,
            );
        }
        const normalizedType = normalizeContentType(contentType);
        if (!normalizedType || !this.allowedContentTypes.has(normalizedType)) {
            throw new Error(`Unsupported blob content type: "${contentType}"`);
        }

        const safeFilename = sanitizeOptionalFilename(filename);
        const ext = extractSafeExtension(safeFilename);
        const key = assertSafeSegment(
            "key",
            `blob-${Date.now().toString(36)}-${crypto.randomBytes(12).toString("hex")}${ext}`,
        );
        const meta: StoredBlobMetadata = {
            key,
            workspaceId: safeWs,
            contentType: normalizedType,
            size: bytes.byteLength,
            ...(safeFilename ? {filename: safeFilename} : {}),
            createdAt: new Date().toISOString(),
        };

        if (this.memoryStore) {
            let wsBucket = this.memoryStore.get(safeWs);
            if (!wsBucket) {
                wsBucket = new Map();
                this.memoryStore.set(safeWs, wsBucket);
            }
            wsBucket.set(key, {
                bytes: new Uint8Array(bytes),
                meta,
            });
            return {key, size: meta.size, contentType: meta.contentType};
        }

        const {workspaceDir, binPath, metaPath} = this.resolvePaths(safeWs, key);
        await fs.mkdir(workspaceDir, {recursive: true});
        await fs.writeFile(binPath, bytes);
        await fs.writeFile(metaPath, JSON.stringify(meta), "utf8");
        return {key, size: meta.size, contentType: meta.contentType};
    }

    async get(workspaceId: string, key: string): Promise<{bytes: Uint8Array; contentType: string} | null> {
        const safeWs = assertSafeSegment("workspaceId", workspaceId);
        const safeKey = assertSafeSegment("key", key);

        if (this.memoryStore) {
            const entry = this.memoryStore.get(safeWs)?.get(safeKey);
            if (!entry) return null;
            return {
                bytes: new Uint8Array(entry.bytes),
                contentType: entry.meta.contentType,
            };
        }

        const {binPath, metaPath} = this.resolvePaths(safeWs, safeKey);
        let buf: Buffer;
        try {
            buf = await fs.readFile(binPath);
        } catch (error) {
            if ((error as NodeJS.ErrnoException)?.code === "ENOENT") {
                return null;
            }
            throw error;
        }

        let contentType = "application/octet-stream";
        try {
            const rawMeta = await fs.readFile(metaPath, "utf8");
            const parsed = JSON.parse(rawMeta) as Partial<StoredBlobMetadata>;
            if (typeof parsed.contentType === "string" && parsed.contentType.trim()) {
                contentType = normalizeContentType(parsed.contentType) || contentType;
            }
        } catch (error) {
            if ((error as NodeJS.ErrnoException)?.code !== "ENOENT") {
                throw error;
            }
        }

        return {
            bytes: new Uint8Array(buf.buffer, buf.byteOffset, buf.byteLength),
            contentType,
        };
    }

    async delete(workspaceId: string, key: string): Promise<boolean> {
        const safeWs = assertSafeSegment("workspaceId", workspaceId);
        const safeKey = assertSafeSegment("key", key);

        if (this.memoryStore) {
            const wsBucket = this.memoryStore.get(safeWs);
            if (!wsBucket) return false;
            return wsBucket.delete(safeKey);
        }

        const {binPath, metaPath} = this.resolvePaths(safeWs, safeKey);
        let deleted = false;
        for (const target of [binPath, metaPath]) {
            try {
                await fs.unlink(target);
                deleted = true;
            } catch (error) {
                if ((error as NodeJS.ErrnoException)?.code !== "ENOENT") {
                    throw error;
                }
            }
        }
        return deleted;
    }
}
