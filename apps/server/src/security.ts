import type {IncomingMessage, ServerResponse} from "node:http";

export interface RateLimitDecision {
    allowed: boolean;
    limit: number;
    remaining: number;
    resetAtMs: number;
    retryAfterSeconds: number;
}

export interface SlidingWindowRateLimiterOptions {
    maxRequests: number;
    windowMs: number;
    maxBuckets?: number;
}

/**
 * In-memory per-key sliding-window rate limiter with bounded bucket growth.
 * Designed for single-node Fly.io / self-hosted deployments with zero external dependencies.
 */
export class SlidingWindowRateLimiter {
    readonly maxRequests: number;
    readonly windowMs: number;
    private readonly maxBuckets: number;
    private readonly buckets = new Map<string, number[]>();
    private opsSinceSweep = 0;

    constructor(options: SlidingWindowRateLimiterOptions) {
        this.maxRequests = Math.max(1, Math.floor(options.maxRequests));
        this.windowMs = Math.max(1000, Math.floor(options.windowMs));
        this.maxBuckets = Math.max(64, Math.floor(options.maxBuckets ?? 10_000));
    }

    consume(key: string, now = Date.now()): RateLimitDecision {
        const cutoff = now - this.windowMs;
        let timestamps = this.buckets.get(key);
        if (timestamps) {
            let firstValid = 0;
            while (firstValid < timestamps.length && timestamps[firstValid]! <= cutoff) {
                firstValid += 1;
            }
            if (firstValid > 0) {
                timestamps = timestamps.slice(firstValid);
            }
        } else {
            timestamps = [];
        }

        if (timestamps.length >= this.maxRequests) {
            this.buckets.set(key, timestamps);
            const oldest = timestamps[0] ?? now;
            const resetAtMs = oldest + this.windowMs;
            const retryAfterSeconds = Math.max(1, Math.ceil((resetAtMs - now) / 1000));
            return {
                allowed: false,
                limit: this.maxRequests,
                remaining: 0,
                resetAtMs,
                retryAfterSeconds,
            };
        }

        timestamps.push(now);
        this.buckets.set(key, timestamps);
        this.maybeSweep(now);

        const oldest = timestamps[0] ?? now;
        return {
            allowed: true,
            limit: this.maxRequests,
            remaining: Math.max(0, this.maxRequests - timestamps.length),
            resetAtMs: oldest + this.windowMs,
            retryAfterSeconds: 0,
        };
    }

    reset(): void {
        this.buckets.clear();
        this.opsSinceSweep = 0;
    }

    get size(): number {
        return this.buckets.size;
    }

    private maybeSweep(now: number): void {
        this.opsSinceSweep += 1;
        if (this.opsSinceSweep < 250 && this.buckets.size <= this.maxBuckets) {
            return;
        }
        this.opsSinceSweep = 0;
        const cutoff = now - this.windowMs;
        for (const [k, list] of this.buckets.entries()) {
            const latest = list[list.length - 1];
            if (latest === undefined || latest <= cutoff) {
                this.buckets.delete(k);
            }
        }
        // Hard cap eviction (oldest insertion order) if still above maxBuckets under spray attack
        while (this.buckets.size > this.maxBuckets) {
            const oldestKey = this.buckets.keys().next().value;
            if (oldestKey === undefined) break;
            this.buckets.delete(oldestKey);
        }
    }
}

function normalizeIp(raw: string): string {
    const trimmed = raw.trim();
    if (!trimmed) return "";
    if (trimmed.startsWith("::ffff:")) {
        return trimmed.slice("::ffff:".length);
    }
    return trimmed;
}

function firstHeaderValue(value: string | string[] | undefined): string {
    if (typeof value === "string") return value;
    if (Array.isArray(value) && value.length > 0) return value[0] ?? "";
    return "";
}

/**
 * Resolves the client IP address.
 * Only trusts reverse-proxy forwarding headers (`fly-client-ip`, `cf-connecting-ip`,
 * `x-forwarded-for`) when `trustProxy` is explicitly enabled (`TRUST_PROXY=1`).
 */
export function resolveClientIp(req: IncomingMessage, trustProxy: boolean): string {
    if (trustProxy) {
        const flyIp = normalizeIp(firstHeaderValue(req.headers["fly-client-ip"]));
        if (flyIp) return flyIp;

        const cfIp = normalizeIp(firstHeaderValue(req.headers["cf-connecting-ip"]));
        if (cfIp) return cfIp;

        const xff = firstHeaderValue(req.headers["x-forwarded-for"]);
        if (xff) {
            const firstHop = normalizeIp(xff.split(",")[0] ?? "");
            if (firstHop) return firstHop;
        }
    }
    return normalizeIp(req.socket?.remoteAddress ?? "") || "unknown";
}

/**
 * Resolves the effective request protocol (`"https"` or `"http"`).
 * Respects `x-forwarded-proto` only when `trustProxy` is enabled.
 */
export function resolveRequestProtocol(req: IncomingMessage, trustProxy: boolean): "http" | "https" {
    if (trustProxy) {
        const forwarded = firstHeaderValue(req.headers["x-forwarded-proto"])
            .split(",")[0]
            ?.trim()
            .toLowerCase();
        if (forwarded === "https") return "https";
        if (forwarded === "http") return "http";
    }
    const encrypted = Boolean((req.socket as {encrypted?: boolean} | undefined)?.encrypted);
    return encrypted ? "https" : "http";
}

export function normalizeOrigin(raw: string): string {
    const trimmed = raw.trim();
    if (!trimmed) return "";
    if (trimmed === "*") return "*";
    try {
        const parsed = new URL(trimmed);
        return `${parsed.protocol.toLowerCase()}//${parsed.host.toLowerCase()}`;
    } catch {
        return trimmed.replace(/\/+$/, "").toLowerCase();
    }
}

export function parseAllowedOrigins(raw?: string | readonly string[] | null): string[] {
    if (!raw) return [];
    const items = typeof raw === "string" ? raw.split(",") : Array.from(raw);
    const out: string[] = [];
    const seen = new Set<string>();
    for (const item of items) {
        const normalized = normalizeOrigin(String(item));
        if (normalized && !seen.has(normalized)) {
            seen.add(normalized);
            out.push(normalized);
        }
    }
    return out;
}

export function isOriginAllowed(origin: string, allowlist: readonly string[]): boolean {
    if (allowlist.length === 0) return true;
    if (allowlist.includes("*")) return true;
    const normalized = normalizeOrigin(origin);
    if (!normalized) return false;
    return allowlist.includes(normalized);
}

export function isStateMutatingMethod(method?: string): boolean {
    const m = (method ?? "").toUpperCase();
    return m === "POST" || m === "PUT" || m === "PATCH" || m === "DELETE";
}

/**
 * Validates that a browser `Origin` header on a state-mutating request is permitted when
 * an explicit CORS allowlist (`CORS_ALLOWED_ORIGINS`) is configured.
 * Same-origin requests matching the effective request `Host` are always allowed.
 */
export function checkRequestOriginAllowed(
    req: IncomingMessage,
    allowlist: readonly string[],
    trustProxy: boolean,
): {ok: true} | {ok: false; origin: string} {
    if (allowlist.length === 0 || allowlist.includes("*")) {
        return {ok: true};
    }
    const rawOrigin = firstHeaderValue(req.headers.origin).trim();
    if (!rawOrigin) {
        return {ok: true};
    }
    const normalized = normalizeOrigin(rawOrigin);
    if (allowlist.includes(normalized)) {
        return {ok: true};
    }
    // Always allow strict same-origin (Origin matches effective proto + Host)
    const host = firstHeaderValue(req.headers.host).trim().toLowerCase();
    if (host) {
        const proto = resolveRequestProtocol(req, trustProxy);
        if (normalized === `${proto}://${host}`) {
            return {ok: true};
        }
    }
    return {ok: false, origin: rawOrigin};
}

export function applySecurityHeaders(
    res: ServerResponse,
    options: {isHttps: boolean},
): void {
    res.setHeader("x-content-type-options", "nosniff");
    res.setHeader("x-frame-options", "SAMEORIGIN");
    res.setHeader("referrer-policy", "strict-origin-when-cross-origin");
    res.setHeader("permissions-policy", "camera=(), microphone=(), geolocation=()");
    if (options.isHttps) {
        res.setHeader("strict-transport-security", "max-age=31536000; includeSubDomains");
    }
}

export function setRateLimitHeaders(res: ServerResponse, decision: RateLimitDecision): void {
    res.setHeader("x-ratelimit-limit", String(decision.limit));
    res.setHeader("x-ratelimit-remaining", String(decision.remaining));
    res.setHeader("x-ratelimit-reset", String(Math.ceil(decision.resetAtMs / 1000)));
    if (!decision.allowed) {
        res.setHeader("retry-after", String(decision.retryAfterSeconds));
    }
}
