import crypto from "node:crypto";
import type {WorkspaceTier} from "@barocss/office-schemas";

export type BillingProvider = "polar" | "lemonsqueezy" | "none";
export type BillingPlanId = "free" | "pro" | "business";
export type BillingSubscriptionStatus = "active" | "trialing" | "past_due" | "canceled";

export interface PlanQuotaLimits {
    plan: BillingPlanId;
    label: string;
    monthlyPriceUsd: number;
    workspaceTier: WorkspaceTier;
    maxUnits: number;
    maxBlobBytes: number;
    maxMcpCallsPerMonth: number;
    maxSeats: number;
}

export const PLAN_QUOTAS: Record<BillingPlanId, PlanQuotaLimits> = {
    free: {
        plan: "free",
        label: "Free (Personal)",
        monthlyPriceUsd: 0,
        workspaceTier: "personal",
        maxUnits: 25,
        maxBlobBytes: 100 * 1024 * 1024, // 100 MB
        maxMcpCallsPerMonth: 1_000,
        maxSeats: 1,
    },
    pro: {
        plan: "pro",
        label: "Pro (Team)",
        monthlyPriceUsd: 19,
        workspaceTier: "team",
        maxUnits: 500,
        maxBlobBytes: 5 * 1024 * 1024 * 1024, // 5 GB
        maxMcpCallsPerMonth: 25_000,
        maxSeats: 15,
    },
    business: {
        plan: "business",
        label: "Business (Company)",
        monthlyPriceUsd: 59,
        workspaceTier: "company",
        maxUnits: 10_000,
        maxBlobBytes: 50 * 1024 * 1024 * 1024, // 50 GB
        maxMcpCallsPerMonth: 250_000,
        maxSeats: 250,
    },
};

export interface BillingConfig {
    provider: BillingProvider;
    webhookSecret?: string;
    enforceQuotas: boolean;
    checkoutProUrl?: string;
    checkoutBusinessUrl?: string;
    portalUrl?: string;
    productProId?: string;
    productBusinessId?: string;
    quotaOverrides?: Partial<Record<BillingPlanId, Partial<PlanQuotaLimits>>>;
}

export function planForWorkspaceTier(tier: WorkspaceTier): BillingPlanId {
    if (tier === "company") return "business";
    if (tier === "team") return "pro";
    return "free";
}

export function resolvePlanQuotas(
    plan: BillingPlanId,
    overrides?: Partial<Record<BillingPlanId, Partial<PlanQuotaLimits>>>,
): PlanQuotaLimits {
    const base = PLAN_QUOTAS[plan] ?? PLAN_QUOTAS.free;
    const patch = overrides?.[plan];
    return patch ? {...base, ...patch} : base;
}

export function currentBillingPeriodYm(now = new Date()): string {
    const y = now.getUTCFullYear();
    const m = String(now.getUTCMonth() + 1).padStart(2, "0");
    return `${y}-${m}`;
}

export function parseBillingConfigFromEnv(env: NodeJS.ProcessEnv = process.env): BillingConfig {
    const rawProvider = (env.BILLING_PROVIDER ?? "none").trim().toLowerCase();
    const provider: BillingProvider =
        rawProvider === "polar" || rawProvider === "lemonsqueezy" ? rawProvider : "none";
    return {
        provider,
        webhookSecret: env.BILLING_WEBHOOK_SECRET?.trim() || undefined,
        enforceQuotas: env.BILLING_ENFORCE_QUOTAS === "1",
        checkoutProUrl: env.BILLING_CHECKOUT_PRO_URL?.trim() || undefined,
        checkoutBusinessUrl: env.BILLING_CHECKOUT_BUSINESS_URL?.trim() || undefined,
        portalUrl: env.BILLING_PORTAL_URL?.trim() || undefined,
        productProId: env.BILLING_PRODUCT_PRO_ID?.trim() || undefined,
        productBusinessId: env.BILLING_PRODUCT_BUSINESS_ID?.trim() || undefined,
    };
}

export function buildWorkspaceCheckoutUrl(
    baseUrl: string | undefined,
    provider: BillingProvider,
    workspaceId: string,
): string | null {
    if (!baseUrl) return null;
    try {
        const parsed = new URL(baseUrl);
        if (provider === "lemonsqueezy") {
            parsed.searchParams.set("checkout[custom][workspace_id]", workspaceId);
        } else {
            parsed.searchParams.set("metadata[workspace_id]", workspaceId);
        }
        return parsed.toString();
    } catch {
        return baseUrl;
    }
}

/**
 * Verifies a Polar.sh Standard Webhooks HMAC-SHA256 signature (`webhook-id`, `webhook-timestamp`, `webhook-signature`).
 */
export function verifyPolarWebhookSignature(
    rawBody: Buffer,
    headers: Record<string, string | string[] | undefined>,
    secret: string,
): boolean {
    const webhookId = typeof headers["webhook-id"] === "string" ? headers["webhook-id"].trim() : "";
    const timestamp =
        typeof headers["webhook-timestamp"] === "string" ? headers["webhook-timestamp"].trim() : "";
    const sigHeader =
        typeof headers["webhook-signature"] === "string" ? headers["webhook-signature"].trim() : "";
    if (!webhookId || !timestamp || !sigHeader || !secret) return false;

    const signedPayload = `${webhookId}.${timestamp}.${rawBody.toString("utf8")}`;
    const expected = crypto.createHmac("sha256", secret).update(signedPayload, "utf8").digest("base64");
    const expectedBuf = Buffer.from(expected, "utf8");

    for (const part of sigHeader.split(/\s+/)) {
        const [version, sig] = part.split(",", 2);
        if (version !== "v1" || !sig) continue;
        const actualBuf = Buffer.from(sig, "utf8");
        if (actualBuf.length === expectedBuf.length && crypto.timingSafeEqual(actualBuf, expectedBuf)) {
            return true;
        }
    }
    return false;
}

/**
 * Verifies a Lemon Squeezy HMAC-SHA256 hex signature (`x-signature`).
 */
export function verifyLemonSqueezyWebhookSignature(
    rawBody: Buffer,
    signatureHeader: string | undefined,
    secret: string,
): boolean {
    if (!signatureHeader || !secret) return false;
    const expectedHex = crypto.createHmac("sha256", secret).update(rawBody).digest("hex");
    const actualHex = signatureHeader.trim().toLowerCase();
    if (actualHex.length !== expectedHex.length) return false;
    try {
        return crypto.timingSafeEqual(Buffer.from(actualHex, "utf8"), Buffer.from(expectedHex, "utf8"));
    } catch {
        return false;
    }
}

export interface NormalizedBillingWebhookEvent {
    provider: "polar" | "lemonsqueezy";
    eventType: string;
    workspaceId: string;
    plan: BillingPlanId;
    status: BillingSubscriptionStatus;
    customerId?: string;
    subscriptionId?: string;
    seats?: number;
    currentPeriodEnd?: string | null;
}

function inferPlanFromHint(
    hint: string | undefined,
    productId: string | undefined,
    config: BillingConfig,
): BillingPlanId {
    const normalizedHint = (hint ?? "").trim().toLowerCase();
    if (normalizedHint === "business" || normalizedHint === "company") return "business";
    if (normalizedHint === "pro" || normalizedHint === "team") return "pro";
    if (normalizedHint === "free" || normalizedHint === "personal") return "free";
    if (productId && config.productBusinessId && productId === config.productBusinessId) return "business";
    if (productId && config.productProId && productId === config.productProId) return "pro";
    if (normalizedHint.includes("business") || normalizedHint.includes("company")) return "business";
    if (normalizedHint.includes("pro") || normalizedHint.includes("team")) return "pro";
    return "pro";
}

function normalizeSubscriptionStatus(rawStatus: string | undefined, eventType: string): BillingSubscriptionStatus {
    const s = (rawStatus ?? "").trim().toLowerCase();
    const e = eventType.trim().toLowerCase();
    if (s === "canceled" || s === "cancelled" || s === "revoked" || s === "expired" || e.includes("revoked") || e.includes("expired") || e.includes("canceled") || e.includes("cancelled")) {
        return "canceled";
    }
    if (s === "past_due" || s === "unpaid") return "past_due";
    if (s === "trialing" || s === "on_trial") return "trialing";
    return "active";
}

/**
 * Normalizes Polar.sh and Lemon Squeezy webhook payloads into a single workspace subscription update.
 */
export function normalizeBillingWebhookEvent(
    provider: "polar" | "lemonsqueezy",
    payload: Record<string, unknown>,
    config: BillingConfig,
): NormalizedBillingWebhookEvent | null {
    if (provider === "polar") {
        const eventType = String(payload.type ?? "");
        const data = (payload.data ?? {}) as Record<string, unknown>;
        const metadata = (data.metadata ?? {}) as Record<string, unknown>;
        const workspaceId = String(metadata.workspace_id ?? metadata.workspaceId ?? "").trim();
        if (!workspaceId) return null;

        const product = (data.product ?? {}) as Record<string, unknown>;
        const productId = typeof data.product_id === "string"
            ? data.product_id
            : typeof product.id === "string"
              ? product.id
              : undefined;
        const planHint =
            typeof metadata.plan === "string"
                ? metadata.plan
                : typeof product.name === "string"
                  ? product.name
                  : undefined;

        const status = normalizeSubscriptionStatus(
            typeof data.status === "string" ? data.status : undefined,
            eventType,
        );
        const plan: BillingPlanId =
            status === "canceled" ? "free" : inferPlanFromHint(planHint, productId, config);

        return {
            provider: "polar",
            eventType,
            workspaceId,
            plan,
            status,
            customerId: typeof data.customer_id === "string" ? data.customer_id : undefined,
            subscriptionId: typeof data.id === "string" ? data.id : undefined,
            seats: typeof data.seats === "number" && data.seats > 0 ? Math.floor(data.seats) : undefined,
            currentPeriodEnd:
                typeof data.current_period_end === "string" ? data.current_period_end : null,
        };
    }

    // Lemon Squeezy
    const meta = (payload.meta ?? {}) as Record<string, unknown>;
    const customData = (meta.custom_data ?? {}) as Record<string, unknown>;
    const eventType = String(meta.event_name ?? "");
    const data = (payload.data ?? {}) as Record<string, unknown>;
    const attrs = (data.attributes ?? {}) as Record<string, unknown>;
    const workspaceId = String(customData.workspace_id ?? customData.workspaceId ?? "").trim();
    if (!workspaceId) return null;

    const productId =
        attrs.product_id !== undefined && attrs.product_id !== null ? String(attrs.product_id) : undefined;
    const planHint =
        typeof customData.plan === "string"
            ? customData.plan
            : typeof attrs.variant_name === "string"
              ? attrs.variant_name
              : typeof attrs.product_name === "string"
                ? attrs.product_name
                : undefined;

    const status = normalizeSubscriptionStatus(
        typeof attrs.status === "string" ? attrs.status : undefined,
        eventType,
    );
    const plan: BillingPlanId =
        status === "canceled" ? "free" : inferPlanFromHint(planHint, productId, config);

    return {
        provider: "lemonsqueezy",
        eventType,
        workspaceId,
        plan,
        status,
        customerId: attrs.customer_id !== undefined ? String(attrs.customer_id) : undefined,
        subscriptionId: data.id !== undefined ? String(data.id) : undefined,
        currentPeriodEnd:
            typeof attrs.renews_at === "string"
                ? attrs.renews_at
                : typeof attrs.ends_at === "string"
                  ? attrs.ends_at
                  : null,
    };
}
