import crypto from "node:crypto";
import path from "node:path";
import {ALLOWED_BLOB_CONTENT_TYPES, DEFAULT_MAX_BLOB_BYTES, LocalBlobStorageAdapter} from "./local-blob-store.ts";
import type {BlobStorageAdapter} from "./types.ts";

export type BlobStorageMode = "local" | "s3" | "r2";

export interface S3BlobStorageOptions {
    /** S3 or R2 bucket name */
    bucket: string;
    /** Region (e.g. `"auto"` for Cloudflare R2, `"us-east-1"` or `"ap-northeast-2"` for AWS S3) */
    region?: string;
    /** Custom S3-compatible endpoint (required for Cloudflare R2 / MinIO, e.g. `https://<account>.r2.cloudflarestorage.com`) */
    endpoint?: string;
    /** AWS / R2 Access Key ID */
    accessKeyId: string;
    /** AWS / R2 Secret Access Key */
    secretAccessKey: string;
    /** Optional key prefix inside the bucket (e.g. `"barocss-blobs"`) */
    prefix?: string;
    /** Use path-style URLs (`endpoint/bucket/key`). Defaults to `true` when `endpoint` is provided, `false` for AWS S3. */
    forcePathStyle?: boolean;
    /** Maximum allowed upload size in bytes (defaults to 15 MB) */
    maxBytes?: number;
    /** Allowed MIME types */
    allowedContentTypes?: ReadonlySet<string> | Iterable<string>;
    /** Optional custom `fetch` implementation (for testing) */
    fetchImpl?: typeof fetch;
    /** Storage provider label (`"s3"` or `"r2"`) */
    provider?: "s3" | "r2";
}

const SAFE_SEGMENT_RE = /^[a-zA-Z0-9._-]+$/;
const SAFE_EXT_RE = /^\.[a-zA-Z0-9]{1,10}$/;
const EMPTY_SHA256 = "e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855";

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

function sha256Hex(data: Uint8Array | string): string {
    return crypto.createHash("sha256").update(data).digest("hex");
}

function hmacSha256(key: Buffer | string, data: string): Buffer {
    return crypto.createHmac("sha256", key).update(data, "utf8").digest();
}

function encodeRfc3986(segment: string): string {
    return encodeURIComponent(segment).replace(/[!'()*]/g, ch =>
        `%${ch.charCodeAt(0).toString(16).toUpperCase()}`,
    );
}

function formatAmzDate(date: Date): {amzDate: string; dateStamp: string} {
    const iso = date.toISOString(); // YYYY-MM-DDTHH:mm:ss.sssZ
    const dateStamp = `${iso.slice(0, 4)}${iso.slice(5, 7)}${iso.slice(8, 10)}`;
    const timeStamp = `${iso.slice(11, 13)}${iso.slice(14, 16)}${iso.slice(17, 19)}`;
    return {
        dateStamp,
        amzDate: `${dateStamp}T${timeStamp}Z`,
    };
}

export interface SignedS3Request {
    url: string;
    headers: Record<string, string>;
}

/**
 * Computes an AWS Signature Version 4 (SigV4) signed request for S3 / Cloudflare R2 / MinIO.
 */
export function signS3Request(input: {
    method: "GET" | "PUT" | "DELETE" | "HEAD";
    url: URL;
    region: string;
    accessKeyId: string;
    secretAccessKey: string;
    payload?: Uint8Array;
    contentType?: string;
    extraHeaders?: Record<string, string>;
    now?: Date;
}): SignedS3Request {
    const {amzDate, dateStamp} = formatAmzDate(input.now ?? new Date());
    const payloadHash = input.payload ? sha256Hex(input.payload) : EMPTY_SHA256;

    const canonicalHeadersMap = new Map<string, string>();
    canonicalHeadersMap.set("host", input.url.host);
    canonicalHeadersMap.set("x-amz-content-sha256", payloadHash);
    canonicalHeadersMap.set("x-amz-date", amzDate);
    if (input.contentType) {
        canonicalHeadersMap.set("content-type", input.contentType);
    }
    if (input.extraHeaders) {
        for (const [k, v] of Object.entries(input.extraHeaders)) {
            const lower = k.trim().toLowerCase();
            if (lower && v !== undefined) {
                canonicalHeadersMap.set(lower, v.trim().replace(/\s+/g, " "));
            }
        }
    }

    const sortedHeaderNames = Array.from(canonicalHeadersMap.keys()).sort();
    const canonicalHeaders = sortedHeaderNames
        .map(name => `${name}:${canonicalHeadersMap.get(name)!}\n`)
        .join("");
    const signedHeaders = sortedHeaderNames.join(";");

    const canonicalUri = input.url.pathname
        .split("/")
        .map(seg => encodeRfc3986(decodeURIComponent(seg)))
        .join("/");

    const queryPairs: Array<[string, string]> = [];
    input.url.searchParams.forEach((value, key) => {
        queryPairs.push([encodeRfc3986(key), encodeRfc3986(value)]);
    });
    queryPairs.sort((a, b) => (a[0] === b[0] ? a[1].localeCompare(b[1]) : a[0].localeCompare(b[0])));
    const canonicalQuery = queryPairs.map(([k, v]) => `${k}=${v}`).join("&");

    const canonicalRequest = [
        input.method,
        canonicalUri || "/",
        canonicalQuery,
        canonicalHeaders,
        signedHeaders,
        payloadHash,
    ].join("\n");

    const credentialScope = `${dateStamp}/${input.region}/s3/aws4_request`;
    const stringToSign = [
        "AWS4-HMAC-SHA256",
        amzDate,
        credentialScope,
        sha256Hex(canonicalRequest),
    ].join("\n");

    const kDate = hmacSha256(`AWS4${input.secretAccessKey}`, dateStamp);
    const kRegion = hmacSha256(kDate, input.region);
    const kService = hmacSha256(kRegion, "s3");
    const kSigning = hmacSha256(kService, "aws4_request");
    const signature = crypto
        .createHmac("sha256", kSigning)
        .update(stringToSign, "utf8")
        .digest("hex");

    const authorization = `AWS4-HMAC-SHA256 Credential=${input.accessKeyId}/${credentialScope}, SignedHeaders=${signedHeaders}, Signature=${signature}`;

    const headers: Record<string, string> = {};
    for (const name of sortedHeaderNames) {
        if (name === "host") continue; // Node fetch manages Host header from URL
        headers[name] = canonicalHeadersMap.get(name)!;
    }
    headers.authorization = authorization;

    return {
        url: input.url.toString(),
        headers,
    };
}

/**
 * Zero-dependency S3 / Cloudflare R2 / MinIO binary object storage adapter using native AWS SigV4 signing.
 */
export class S3BlobStorageAdapter implements BlobStorageAdapter {
    readonly bucket: string;
    readonly region: string;
    readonly endpoint: string | null;
    readonly prefix: string;
    readonly forcePathStyle: boolean;
    readonly provider: "s3" | "r2";
    private readonly accessKeyId: string;
    private readonly secretAccessKey: string;
    private readonly maxBytes: number;
    private readonly allowedContentTypes: ReadonlySet<string>;
    private readonly fetchImpl: typeof fetch;

    constructor(options: S3BlobStorageOptions) {
        const bucket = options.bucket?.trim();
        const accessKeyId = options.accessKeyId?.trim();
        const secretAccessKey = options.secretAccessKey?.trim();
        if (!bucket) throw new Error("S3BlobStorageAdapter requires a non-empty bucket name (S3_BUCKET)");
        if (!accessKeyId || !secretAccessKey) {
            throw new Error(
                "S3BlobStorageAdapter requires S3_ACCESS_KEY_ID and S3_SECRET_ACCESS_KEY credentials",
            );
        }

        this.bucket = bucket;
        this.provider = options.provider ?? "s3";
        this.region = options.region?.trim() || (this.provider === "r2" ? "auto" : "us-east-1");
        this.endpoint = options.endpoint?.trim() ? options.endpoint.trim().replace(/\/+$/, "") : null;
        if (this.provider === "r2" && !this.endpoint) {
            throw new Error(
                "Cloudflare R2 storage requires S3_ENDPOINT (e.g. https://<account-id>.r2.cloudflarestorage.com)",
            );
        }
        this.prefix = (options.prefix ?? "")
            .split("/")
            .map(s => s.trim())
            .filter(Boolean)
            .map(s => assertSafeSegment("prefix segment", s))
            .join("/");
        this.forcePathStyle = options.forcePathStyle ?? Boolean(this.endpoint);
        this.accessKeyId = accessKeyId;
        this.secretAccessKey = secretAccessKey;
        this.maxBytes =
            typeof options.maxBytes === "number" && Number.isFinite(options.maxBytes) && options.maxBytes > 0
                ? Math.floor(options.maxBytes)
                : DEFAULT_MAX_BLOB_BYTES;
        this.allowedContentTypes = options.allowedContentTypes
            ? new Set(Array.from(options.allowedContentTypes, ct => normalizeContentType(ct)))
            : ALLOWED_BLOB_CONTENT_TYPES;
        this.fetchImpl = options.fetchImpl ?? globalThis.fetch;
    }

    buildObjectUrl(workspaceId: string, key: string): URL {
        const safeWs = assertSafeSegment("workspaceId", workspaceId);
        const safeKey = assertSafeSegment("key", key);
        const objectPathSegments = this.prefix
            ? [...this.prefix.split("/"), safeWs, safeKey]
            : [safeWs, safeKey];
        const encodedObjectPath = objectPathSegments.map(encodeRfc3986).join("/");

        if (this.endpoint) {
            const base = new URL(this.endpoint);
            const basePath = base.pathname.replace(/\/+$/, "");
            if (this.forcePathStyle) {
                base.pathname = `${basePath}/${encodeRfc3986(this.bucket)}/${encodedObjectPath}`;
            } else {
                base.hostname = `${this.bucket}.${base.hostname}`;
                base.pathname = `${basePath}/${encodedObjectPath}`;
            }
            return base;
        }

        if (this.forcePathStyle) {
            return new URL(
                `https://s3.${this.region}.amazonaws.com/${encodeRfc3986(this.bucket)}/${encodedObjectPath}`,
            );
        }
        return new URL(
            `https://${this.bucket}.s3.${this.region}.amazonaws.com/${encodedObjectPath}`,
        );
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

        const objectUrl = this.buildObjectUrl(safeWs, key);
        const extraHeaders: Record<string, string> = {
            "x-amz-meta-workspace-id": safeWs,
        };
        if (safeFilename) {
            extraHeaders["x-amz-meta-filename"] = encodeURIComponent(safeFilename);
        }

        const signed = signS3Request({
            method: "PUT",
            url: objectUrl,
            region: this.region,
            accessKeyId: this.accessKeyId,
            secretAccessKey: this.secretAccessKey,
            payload: bytes,
            contentType: normalizedType,
            extraHeaders,
        });

        const response = await this.fetchImpl(signed.url, {
            method: "PUT",
            headers: signed.headers,
            body: Buffer.from(bytes),
        });
        if (!response.ok) {
            const errBody = await response.text().catch(() => "");
            throw new Error(
                `S3 PUT failed (${response.status} ${response.statusText})${errBody ? `: ${errBody.slice(0, 200)}` : ""}`,
            );
        }

        return {
            key,
            size: bytes.byteLength,
            contentType: normalizedType,
        };
    }

    async get(workspaceId: string, key: string): Promise<{bytes: Uint8Array; contentType: string} | null> {
        const objectUrl = this.buildObjectUrl(workspaceId, key);
        const signed = signS3Request({
            method: "GET",
            url: objectUrl,
            region: this.region,
            accessKeyId: this.accessKeyId,
            secretAccessKey: this.secretAccessKey,
        });

        const response = await this.fetchImpl(signed.url, {
            method: "GET",
            headers: signed.headers,
        });
        if (response.status === 404) {
            return null;
        }
        if (!response.ok) {
            const errBody = await response.text().catch(() => "");
            throw new Error(
                `S3 GET failed (${response.status} ${response.statusText})${errBody ? `: ${errBody.slice(0, 200)}` : ""}`,
            );
        }

        const arrayBuf = await response.arrayBuffer();
        const contentType =
            normalizeContentType(response.headers.get("content-type") ?? "") || "application/octet-stream";
        return {
            bytes: new Uint8Array(arrayBuf),
            contentType,
        };
    }

    async delete(workspaceId: string, key: string): Promise<boolean> {
        const objectUrl = this.buildObjectUrl(workspaceId, key);
        const signed = signS3Request({
            method: "DELETE",
            url: objectUrl,
            region: this.region,
            accessKeyId: this.accessKeyId,
            secretAccessKey: this.secretAccessKey,
        });

        const response = await this.fetchImpl(signed.url, {
            method: "DELETE",
            headers: signed.headers,
        });
        if (response.status === 404) {
            return false;
        }
        if (!response.ok) {
            const errBody = await response.text().catch(() => "");
            throw new Error(
                `S3 DELETE failed (${response.status} ${response.statusText})${errBody ? `: ${errBody.slice(0, 200)}` : ""}`,
            );
        }
        return true;
    }
}

export function resolveBlobStorageMode(raw?: string): BlobStorageMode {
    const normalized = (raw ?? "local").trim().toLowerCase();
    if (normalized === "s3" || normalized === "r2" || normalized === "local") {
        return normalized;
    }
    throw new Error(`Invalid BLOB_STORAGE value "${raw}": expected "local", "s3", or "r2"`);
}

/**
 * Creates a `BlobStorageAdapter` from environment variables (`BLOB_STORAGE=local|s3|r2`).
 */
export function createBlobStorageFromEnv(
    dataDir: string | null,
    env: NodeJS.ProcessEnv = process.env,
): {adapter: BlobStorageAdapter; mode: BlobStorageMode} {
    const mode = resolveBlobStorageMode(env.BLOB_STORAGE);
    if (mode === "local") {
        return {
            adapter: new LocalBlobStorageAdapter(dataDir),
            mode: "local",
        };
    }

    const forcePathStyleRaw = env.S3_FORCE_PATH_STYLE?.trim().toLowerCase();
    const forcePathStyle =
        forcePathStyleRaw === "1" || forcePathStyleRaw === "true"
            ? true
            : forcePathStyleRaw === "0" || forcePathStyleRaw === "false"
              ? false
              : undefined;

    return {
        adapter: new S3BlobStorageAdapter({
            provider: mode,
            bucket: env.S3_BUCKET ?? "",
            region: env.S3_REGION,
            endpoint: env.S3_ENDPOINT,
            accessKeyId: env.S3_ACCESS_KEY_ID ?? "",
            secretAccessKey: env.S3_SECRET_ACCESS_KEY ?? "",
            prefix: env.S3_PREFIX,
            forcePathStyle,
        }),
        mode,
    };
}
