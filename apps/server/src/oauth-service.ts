import crypto from "node:crypto";

export type OAuthProviderName = "google" | "github";

export interface OAuthProviderConfig {
    clientId: string;
    clientSecret: string;
    authorizeUrl?: string;
    tokenUrl?: string;
    userInfoUrl?: string;
    emailsUrl?: string;
}

export interface OAuthConfig {
    google?: OAuthProviderConfig;
    github?: OAuthProviderConfig;
    publicBaseUrl?: string;
    fetchImpl?: typeof fetch;
}

export interface OAuthUserProfile {
    provider: OAuthProviderName;
    providerSub: string;
    email: string;
    name: string;
    emailVerified: boolean;
}

interface PendingOAuthState {
    provider: OAuthProviderName;
    inviteToken?: string;
    redirectTo?: string;
    expiresAt: number;
}

const DEFAULT_ENDPOINTS: Record<
    OAuthProviderName,
    {authorizeUrl: string; tokenUrl: string; userInfoUrl: string; emailsUrl?: string; scope: string}
> = {
    google: {
        authorizeUrl: "https://accounts.google.com/o/oauth2/v2/auth",
        tokenUrl: "https://oauth2.googleapis.com/token",
        userInfoUrl: "https://openidconnect.googleapis.com/v1/userinfo",
        scope: "openid email profile",
    },
    github: {
        authorizeUrl: "https://github.com/login/oauth/authorize",
        tokenUrl: "https://github.com/login/oauth/access_token",
        userInfoUrl: "https://api.github.com/user",
        emailsUrl: "https://api.github.com/user/emails",
        scope: "read:user user:email",
    },
};

export function parseOAuthConfigFromEnv(env: NodeJS.ProcessEnv = process.env): OAuthConfig {
    const config: OAuthConfig = {};
    if (env.PUBLIC_BASE_URL?.trim()) {
        config.publicBaseUrl = env.PUBLIC_BASE_URL.trim().replace(/\/+$/, "");
    }
    if (env.OAUTH_GOOGLE_CLIENT_ID?.trim() && env.OAUTH_GOOGLE_CLIENT_SECRET?.trim()) {
        config.google = {
            clientId: env.OAUTH_GOOGLE_CLIENT_ID.trim(),
            clientSecret: env.OAUTH_GOOGLE_CLIENT_SECRET.trim(),
        };
    }
    if (env.OAUTH_GITHUB_CLIENT_ID?.trim() && env.OAUTH_GITHUB_CLIENT_SECRET?.trim()) {
        config.github = {
            clientId: env.OAUTH_GITHUB_CLIENT_ID.trim(),
            clientSecret: env.OAUTH_GITHUB_CLIENT_SECRET.trim(),
        };
    }
    return config;
}

export function isOAuthProviderName(value: string): value is OAuthProviderName {
    return value === "google" || value === "github";
}

/**
 * Manages Google & GitHub OAuth 2.0 authorization URLs, CSRF state verification, and token/profile exchange.
 */
export class OAuthService {
    private readonly config: OAuthConfig;
    private readonly fetchImpl: typeof fetch;
    private readonly states = new Map<string, PendingOAuthState>();

    constructor(config: OAuthConfig = {}) {
        this.config = config;
        this.fetchImpl = config.fetchImpl ?? globalThis.fetch;
    }

    listEnabledProviders(): OAuthProviderName[] {
        const list: OAuthProviderName[] = [];
        if (this.config.google?.clientId && this.config.google?.clientSecret) {
            list.push("google");
        }
        if (this.config.github?.clientId && this.config.github?.clientSecret) {
            list.push("github");
        }
        return list;
    }

    getProviderConfig(provider: OAuthProviderName): OAuthProviderConfig | null {
        const cfg = this.config[provider];
        if (!cfg?.clientId || !cfg?.clientSecret) return null;
        return cfg;
    }

    resolveCallbackUrl(provider: OAuthProviderName, requestOrigin: string): string {
        const base = this.config.publicBaseUrl || requestOrigin.replace(/\/+$/, "");
        return `${base}/api/auth/oauth/${provider}/callback`;
    }

    createAuthorizationRedirect(input: {
        provider: OAuthProviderName;
        requestOrigin: string;
        inviteToken?: string;
        redirectTo?: string;
    }): {authorizeUrl: string; state: string} {
        const cfg = this.getProviderConfig(input.provider);
        if (!cfg) {
            throw new Error(`OAuth provider "${input.provider}" is not configured`);
        }
        this.pruneExpiredStates();
        const state = crypto.randomBytes(24).toString("base64url");
        this.states.set(state, {
            provider: input.provider,
            inviteToken: input.inviteToken,
            redirectTo: input.redirectTo,
            expiresAt: Date.now() + 10 * 60 * 1000,
        });

        const defaults = DEFAULT_ENDPOINTS[input.provider];
        const url = new URL(cfg.authorizeUrl ?? defaults.authorizeUrl);
        url.searchParams.set("client_id", cfg.clientId);
        url.searchParams.set("redirect_uri", this.resolveCallbackUrl(input.provider, input.requestOrigin));
        url.searchParams.set("response_type", "code");
        url.searchParams.set("scope", defaults.scope);
        url.searchParams.set("state", state);
        if (input.provider === "google") {
            url.searchParams.set("access_type", "online");
            url.searchParams.set("prompt", "select_account");
        }
        return {authorizeUrl: url.toString(), state};
    }

    consumeState(state: string, expectedProvider: OAuthProviderName): PendingOAuthState | null {
        this.pruneExpiredStates();
        const entry = this.states.get(state);
        if (!entry) return null;
        this.states.delete(state);
        if (entry.provider !== expectedProvider || entry.expiresAt <= Date.now()) {
            return null;
        }
        return entry;
    }

    async exchangeCodeForProfile(input: {
        provider: OAuthProviderName;
        code: string;
        requestOrigin: string;
    }): Promise<OAuthUserProfile> {
        const cfg = this.getProviderConfig(input.provider);
        if (!cfg) {
            throw new Error(`OAuth provider "${input.provider}" is not configured`);
        }
        const defaults = DEFAULT_ENDPOINTS[input.provider];
        const redirectUri = this.resolveCallbackUrl(input.provider, input.requestOrigin);

        const tokenParams = new URLSearchParams({
            client_id: cfg.clientId,
            client_secret: cfg.clientSecret,
            code: input.code,
            redirect_uri: redirectUri,
            ...(input.provider === "google" ? {grant_type: "authorization_code"} : {}),
        });

        const tokenRes = await this.fetchImpl(cfg.tokenUrl ?? defaults.tokenUrl, {
            method: "POST",
            headers: {
                "content-type": "application/x-www-form-urlencoded",
                accept: "application/json",
            },
            body: tokenParams.toString(),
        });
        if (!tokenRes.ok) {
            throw new Error(`OAuth token exchange failed (${tokenRes.status})`);
        }
        const tokenData = (await tokenRes.json()) as {access_token?: string; error?: string};
        if (!tokenData.access_token) {
            throw new Error(tokenData.error || "OAuth provider did not return an access_token");
        }

        const userRes = await this.fetchImpl(cfg.userInfoUrl ?? defaults.userInfoUrl, {
            headers: {
                authorization: `Bearer ${tokenData.access_token}`,
                accept: "application/json",
                "user-agent": "BaroCSS-Office/3.0",
            },
        });
        if (!userRes.ok) {
            throw new Error(`OAuth userinfo request failed (${userRes.status})`);
        }

        if (input.provider === "google") {
            const profile = (await userRes.json()) as {
                sub?: string;
                email?: string;
                name?: string;
                email_verified?: boolean;
            };
            const email = (profile.email ?? "").trim().toLowerCase();
            if (!profile.sub || !email) {
                throw new Error("Google profile missing sub or email");
            }
            return {
                provider: "google",
                providerSub: String(profile.sub),
                email,
                name: (profile.name ?? "").trim() || email.split("@")[0] || "Google User",
                emailVerified: profile.email_verified !== false,
            };
        }

        // GitHub
        const ghUser = (await userRes.json()) as {
            id?: number | string;
            login?: string;
            name?: string | null;
            email?: string | null;
        };
        let email = (ghUser.email ?? "").trim().toLowerCase();
        let emailVerified = Boolean(email);
        if (!email) {
            const emailsRes = await this.fetchImpl(cfg.emailsUrl ?? defaults.emailsUrl!, {
                headers: {
                    authorization: `Bearer ${tokenData.access_token}`,
                    accept: "application/json",
                    "user-agent": "BaroCSS-Office/3.0",
                },
            });
            if (emailsRes.ok) {
                const emails = (await emailsRes.json()) as Array<{
                    email?: string;
                    primary?: boolean;
                    verified?: boolean;
                }>;
                const preferred =
                    emails.find(e => e.primary && e.verified && e.email) ??
                    emails.find(e => e.verified && e.email) ??
                    emails.find(e => e.email);
                if (preferred?.email) {
                    email = preferred.email.trim().toLowerCase();
                    emailVerified = Boolean(preferred.verified);
                }
            }
        }
        if (!ghUser.id || !email) {
            throw new Error("GitHub profile missing id or verified email");
        }
        return {
            provider: "github",
            providerSub: String(ghUser.id),
            email,
            name: (ghUser.name ?? ghUser.login ?? "").trim() || email.split("@")[0] || "GitHub User",
            emailVerified,
        };
    }

    private pruneExpiredStates(): void {
        const now = Date.now();
        for (const [key, item] of this.states.entries()) {
            if (item.expiresAt <= now) {
                this.states.delete(key);
            }
        }
    }
}
