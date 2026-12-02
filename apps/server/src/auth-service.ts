import crypto from "node:crypto";

export const SESSION_COOKIE_NAME = "barocss_session";

const SCRYPT_N = 16384;
const SCRYPT_R = 8;
const SCRYPT_P = 1;
const SCRYPT_SALT_BYTES = 16;
const SCRYPT_KEY_BYTES = 64;
const HEX_RE = /^[0-9a-f]+$/i;
const BASIC_EMAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/;

/**
 * Hashes a plaintext password using Node's built-in `crypto.scryptSync` with a random 16-byte salt.
 * Output format: `scrypt$N=16384,r=8,p=1$<saltHex>$<derivedHex>`.
 */
export function hashPassword(password: string): string {
    const salt = crypto.randomBytes(SCRYPT_SALT_BYTES);
    const derived = crypto.scryptSync(password, salt, SCRYPT_KEY_BYTES, {
        N: SCRYPT_N,
        r: SCRYPT_R,
        p: SCRYPT_P,
        maxmem: 32 * 1024 * 1024,
    });
    return `scrypt$N=${SCRYPT_N},r=${SCRYPT_R},p=${SCRYPT_P}$${salt.toString("hex")}$${derived.toString("hex")}`;
}

function parseScryptParams(raw: string): {N: number; r: number; p: number} | null {
    const parts = raw.split(",");
    let N: number | undefined;
    let r: number | undefined;
    let p: number | undefined;
    for (const part of parts) {
        const [k, v] = part.split("=");
        const parsed = Number(v);
        if (!Number.isInteger(parsed) || parsed <= 0) return null;
        if (k === "N") N = parsed;
        else if (k === "r") r = parsed;
        else if (k === "p") p = parsed;
        else return null;
    }
    if (N === undefined || r === undefined || p === undefined) return null;
    if (N < 1024 || N > 1048576 || (N & (N - 1)) !== 0) return null;
    if (r < 1 || r > 64 || p < 1 || p > 16) return null;
    return {N, r, p};
}

/**
 * Verifies a plaintext password against a stored `scrypt$...` hash using constant-time comparison.
 */
export function verifyPassword(password: string, storedHash: string): boolean {
    if (typeof password !== "string" || typeof storedHash !== "string") {
        return false;
    }
    const segments = storedHash.split("$");
    if (segments.length !== 4 || segments[0] !== "scrypt") {
        return false;
    }
    const params = parseScryptParams(segments[1] ?? "");
    const saltHex = segments[2] ?? "";
    const derivedHex = segments[3] ?? "";
    if (
        !params ||
        saltHex.length === 0 ||
        saltHex.length % 2 !== 0 ||
        derivedHex.length === 0 ||
        derivedHex.length % 2 !== 0 ||
        !HEX_RE.test(saltHex) ||
        !HEX_RE.test(derivedHex)
    ) {
        return false;
    }
    try {
        const salt = Buffer.from(saltHex, "hex");
        const expected = Buffer.from(derivedHex, "hex");
        if (salt.length === 0 || expected.length === 0) {
            return false;
        }
        const actual = crypto.scryptSync(password, salt, expected.length, {
            N: params.N,
            r: params.r,
            p: params.p,
            maxmem: Math.max(32 * 1024 * 1024, 256 * params.N * params.r),
        });
        if (actual.length !== expected.length) {
            return false;
        }
        return crypto.timingSafeEqual(actual, expected);
    } catch {
        return false;
    }
}

export function sha256Hex(raw: string): string {
    return crypto.createHash("sha256").update(raw, "utf8").digest("hex");
}

export function generateOpaqueToken(prefix = "", byteLen = 32): {raw: string; hash: string} {
    const safeByteLen = Number.isInteger(byteLen) && byteLen > 0 ? byteLen : 32;
    const tokenBody = crypto.randomBytes(safeByteLen).toString("base64url");
    const raw = prefix ? `${prefix}${tokenBody}` : tokenBody;
    return {
        raw,
        hash: sha256Hex(raw),
    };
}

export function parseCookies(header?: string): Record<string, string> {
    const result: Record<string, string> = {};
    if (typeof header !== "string" || !header.trim()) {
        return result;
    }
    for (const segment of header.split(";")) {
        const eqIdx = segment.indexOf("=");
        if (eqIdx <= 0) continue;
        const name = segment.slice(0, eqIdx).trim();
        if (!name || name === "__proto__" || name === "constructor" || name === "prototype") {
            continue;
        }
        const rawValue = segment.slice(eqIdx + 1).trim();
        try {
            result[name] = decodeURIComponent(rawValue);
        } catch {
            result[name] = rawValue;
        }
    }
    return result;
}

export function buildSessionCookie(
    rawToken: string,
    options: {maxAgeSeconds: number; secure: boolean},
): string {
    const maxAge = Number.isFinite(options.maxAgeSeconds)
        ? Math.max(0, Math.floor(options.maxAgeSeconds))
        : 0;
    const parts = [
        `${SESSION_COOKIE_NAME}=${encodeURIComponent(rawToken)}`,
        "HttpOnly",
        "SameSite=Lax",
        "Path=/",
        `Max-Age=${maxAge}`,
    ];
    if (options.secure) {
        parts.push("Secure");
    }
    return parts.join("; ");
}

export function buildClearSessionCookie(secure: boolean): string {
    const parts = [
        `${SESSION_COOKIE_NAME}=`,
        "HttpOnly",
        "SameSite=Lax",
        "Path=/",
        "Max-Age=0",
    ];
    if (secure) {
        parts.push("Secure");
    }
    return parts.join("; ");
}

/**
 * Normalizes an email address (trimmed lowercase) and validates its basic format.
 * Returns the normalized email string if valid, or `null` otherwise.
 */
export function validateEmail(email: string): string | null {
    if (typeof email !== "string") return null;
    const normalized = email.trim().toLowerCase();
    if (!normalized || normalized.length > 254) return null;
    if (normalized.includes("..")) return null;
    if (!BASIC_EMAIL_RE.test(normalized)) return null;
    return normalized;
}

/**
 * Validates a plaintext password.
 * Returns an error message string if invalid (e.g. shorter than 8 characters), or `null` if valid.
 */
export function validatePassword(password: string): string | null {
    if (typeof password !== "string" || password.length < 8) {
        return "Password must be at least 8 characters long.";
    }
    if (password.length > 1024) {
        return "Password must be at most 1024 characters long.";
    }
    return null;
}
