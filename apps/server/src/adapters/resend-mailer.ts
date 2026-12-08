import crypto from "node:crypto";

export interface EmailMessage {
    to: string;
    subject: string;
    html: string;
    text?: string;
}

export interface EmailSendResult {
    id: string;
    provider: "resend" | "console";
    accepted: boolean;
}

export interface EmailAdapter {
    readonly provider: "resend" | "console";
    send(message: EmailMessage): Promise<EmailSendResult>;
}

export interface ResendEmailAdapterOptions {
    apiKey: string;
    from: string;
    apiBaseUrl?: string;
    fetchImpl?: typeof fetch;
}

function escapeHtml(value: string): string {
    return value
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;")
        .replace(/'/g, "&#39;");
}

/**
 * Zero-dependency Resend HTTP API transactional email adapter.
 */
export class ResendEmailAdapter implements EmailAdapter {
    readonly provider = "resend" as const;
    readonly from: string;
    private readonly apiKey: string;
    private readonly apiBaseUrl: string;
    private readonly fetchImpl: typeof fetch;

    constructor(options: ResendEmailAdapterOptions) {
        if (!options.apiKey?.trim()) {
            throw new Error("ResendEmailAdapter requires RESEND_API_KEY");
        }
        this.apiKey = options.apiKey.trim();
        this.from = options.from?.trim() || "BaroCSS Office <noreply@barocss.com>";
        this.apiBaseUrl = (options.apiBaseUrl ?? "https://api.resend.com").replace(/\/+$/, "");
        this.fetchImpl = options.fetchImpl ?? globalThis.fetch;
    }

    async send(message: EmailMessage): Promise<EmailSendResult> {
        const res = await this.fetchImpl(`${this.apiBaseUrl}/emails`, {
            method: "POST",
            headers: {
                authorization: `Bearer ${this.apiKey}`,
                "content-type": "application/json",
            },
            body: JSON.stringify({
                from: this.from,
                to: [message.to],
                subject: message.subject,
                html: message.html,
                ...(message.text ? {text: message.text} : {}),
            }),
        });
        if (!res.ok) {
            const errText = await res.text().catch(() => "");
            throw new Error(
                `Resend email delivery failed (${res.status} ${res.statusText})${errText ? `: ${errText.slice(0, 200)}` : ""}`,
            );
        }
        const data = (await res.json().catch(() => null)) as {id?: string} | null;
        return {
            id: data?.id || `re_${crypto.randomUUID().slice(0, 12)}`,
            provider: "resend",
            accepted: true,
        };
    }
}

/**
 * Local development & test fallback email adapter that records messages in memory and logs optionally.
 */
export class ConsoleEmailAdapter implements EmailAdapter {
    readonly provider = "console" as const;
    readonly sent: Array<EmailMessage & {id: string; sentAt: string}> = [];
    private readonly silent: boolean;

    constructor(options: {silent?: boolean} = {}) {
        this.silent = options.silent ?? process.env.NODE_ENV === "test";
    }

    async send(message: EmailMessage): Promise<EmailSendResult> {
        const id = `devmail_${crypto.randomUUID().slice(0, 12)}`;
        this.sent.push({
            ...message,
            id,
            sentAt: new Date().toISOString(),
        });
        if (!this.silent) {
            console.log(
                `[barocss-mailer:console] to=${message.to} subject="${message.subject}"${message.text ? ` | ${message.text}` : ""}`,
            );
        }
        return {id, provider: "console", accepted: true};
    }
}

export function createEmailAdapterFromEnv(env: NodeJS.ProcessEnv = process.env): EmailAdapter {
    const apiKey = env.RESEND_API_KEY?.trim();
    if (apiKey) {
        return new ResendEmailAdapter({
            apiKey,
            from: env.EMAIL_FROM?.trim() || "BaroCSS Office <noreply@barocss.com>",
            apiBaseUrl: env.RESEND_API_BASE_URL?.trim() || undefined,
        });
    }
    return new ConsoleEmailAdapter({silent: true});
}

export function buildVerifyEmailMessage(input: {
    to: string;
    userName: string;
    verifyUrl: string;
}): EmailMessage {
    const name = escapeHtml(input.userName || input.to);
    const url = escapeHtml(input.verifyUrl);
    return {
        to: input.to,
        subject: "Verify your BaroCSS Office email address",
        text: `Hi ${input.userName || input.to}, verify your email address: ${input.verifyUrl}`,
        html: `<div style="font-family:system-ui,sans-serif;max-width:520px;margin:0 auto;padding:24px;color:#09090b">
  <h2 style="margin:0 0 12px">Verify your email</h2>
  <p>Hi ${name}, click the button below to verify your BaroCSS Office account email.</p>
  <p style="margin:20px 0"><a href="${url}" style="display:inline-block;padding:10px 18px;border-radius:8px;background:#2563eb;color:#fff;text-decoration:none;font-weight:600">Verify Email Address</a></p>
  <p style="font-size:12px;color:#71717a">Or copy this link: ${url}</p>
</div>`,
    };
}

export function buildPasswordResetMessage(input: {
    to: string;
    userName: string;
    resetUrl: string;
}): EmailMessage {
    const name = escapeHtml(input.userName || input.to);
    const url = escapeHtml(input.resetUrl);
    return {
        to: input.to,
        subject: "Reset your BaroCSS Office password",
        text: `Hi ${input.userName || input.to}, reset your password (valid for 1 hour): ${input.resetUrl}`,
        html: `<div style="font-family:system-ui,sans-serif;max-width:520px;margin:0 auto;padding:24px;color:#09090b">
  <h2 style="margin:0 0 12px">Reset your password</h2>
  <p>Hi ${name}, we received a request to reset your BaroCSS Office password. This link expires in 1 hour.</p>
  <p style="margin:20px 0"><a href="${url}" style="display:inline-block;padding:10px 18px;border-radius:8px;background:#18181b;color:#fff;text-decoration:none;font-weight:600">Reset Password</a></p>
  <p style="font-size:12px;color:#71717a">If you did not request this, you can safely ignore this email.</p>
</div>`,
    };
}

export function buildWorkspaceInviteMessage(input: {
    to: string;
    workspaceName: string;
    inviterName: string;
    role: string;
    inviteUrl: string;
}): EmailMessage {
    const ws = escapeHtml(input.workspaceName);
    const inviter = escapeHtml(input.inviterName);
    const role = escapeHtml(input.role);
    const url = escapeHtml(input.inviteUrl);
    return {
        to: input.to,
        subject: `${input.inviterName} invited you to ${input.workspaceName} on BaroCSS Office`,
        text: `${input.inviterName} invited you as ${input.role} to ${input.workspaceName}: ${input.inviteUrl}`,
        html: `<div style="font-family:system-ui,sans-serif;max-width:520px;margin:0 auto;padding:24px;color:#09090b">
  <h2 style="margin:0 0 12px">You're invited to ${ws}</h2>
  <p><strong>${inviter}</strong> invited you to collaborate in <strong>${ws}</strong> as <code>${role}</code>.</p>
  <p style="margin:20px 0"><a href="${url}" style="display:inline-block;padding:10px 18px;border-radius:8px;background:#2563eb;color:#fff;text-decoration:none;font-weight:600">Accept Invitation</a></p>
  <p style="font-size:12px;color:#71717a">Link: ${url}</p>
</div>`,
    };
}
