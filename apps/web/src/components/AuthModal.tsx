import {useEffect, useState} from "react";
import type {CSSProperties, FormEvent} from "react";
import {AlertCircle, KeyRound, Lock, Mail, ShieldCheck, UserPlus, X} from "lucide-react";
import type {WorkspaceProfile, WorkspaceTier} from "@barocss/office-schemas";
import {useLocale} from "../lib/i18n.ts";
import {Badge, Button, IconButton, Input, SegmentedControl} from "../ui/index.tsx";

export interface AuthUser {
    id: string;
    email: string;
    name: string;
    avatarColor: string;
}

export interface AuthWorkspaceItem {
    id: string;
    name: string;
    tier: WorkspaceTier;
    profile: WorkspaceProfile;
}

export interface AuthModalProps {
    setupRequired: boolean;
    allowSignup: boolean;
    oauthProviders?: Array<"google" | "github">;
    inviteToken?: string | null;
    canDismiss?: boolean;
    fullScreen?: boolean;
    onAuthenticated: (payload: {user: AuthUser; workspaces: AuthWorkspaceItem[]}) => void;
    onClose?: () => void;
}

type AuthTab = "login" | "register" | "reset";

const BACKDROP_STYLE: CSSProperties = {
    position: "fixed",
    inset: 0,
    zIndex: 9800,
    background: "rgba(9, 9, 11, 0.56)",
    backdropFilter: "blur(3px)",
    display: "flex",
    alignItems: "center",
    justifyContent: "center",
    padding: "24px 16px",
};

const FULLSCREEN_STYLE: CSSProperties = {
    position: "fixed",
    inset: 0,
    zIndex: 9800,
    background: "var(--ds-bg-canvas)",
    display: "flex",
    flexDirection: "column",
    alignItems: "center",
    justifyContent: "center",
    padding: "24px 16px",
};

const MODAL_STYLE: CSSProperties = {
    width: "100%",
    maxWidth: 420,
    maxHeight: "calc(100vh - 48px)",
    background: "var(--ds-bg-surface)",
    border: "1px solid var(--ds-border)",
    borderRadius: "var(--ds-radius-lg)",
    boxShadow: "var(--ds-shadow-modal)",
    color: "var(--ds-text)",
    fontFamily: "var(--ds-font-sans)",
    display: "flex",
    flexDirection: "column",
    overflow: "hidden",
};

interface AuthApiResponse {
    user?: AuthUser | null;
    workspaces?: AuthWorkspaceItem[];
    error?: string;
    message?: string;
}

async function parseJsonSafe(res: Response): Promise<AuthApiResponse | null> {
    try {
        return (await res.json()) as AuthApiResponse;
    } catch {
        return null;
    }
}

export function AuthModal({
    setupRequired,
    allowSignup,
    oauthProviders = [],
    inviteToken,
    canDismiss = false,
    fullScreen = false,
    onAuthenticated,
    onClose,
}: AuthModalProps) {
    const {t} = useLocale();
    const signupAllowed = setupRequired || allowSignup || Boolean(inviteToken);
    const initialResetToken =
        typeof window !== "undefined"
            ? new URLSearchParams(window.location.search).get("reset_token")?.trim() || ""
            : "";
    const [tab, setTab] = useState<AuthTab>(
        initialResetToken ? "reset" : setupRequired ? "register" : "login",
    );
    const [name, setName] = useState("");
    const [email, setEmail] = useState("");
    const [password, setPassword] = useState("");
    const [resetToken, setResetToken] = useState(initialResetToken);
    const [resetNotice, setResetNotice] = useState<string | null>(null);
    const [error, setError] = useState<string | null>(null);
    const [submitting, setSubmitting] = useState(false);

    useEffect(() => {
        if (setupRequired) {
            setTab("register");
        } else if (!signupAllowed && tab === "register") {
            setTab("login");
        }
    }, [setupRequired, signupAllowed, tab]);

    useEffect(() => {
        if (!canDismiss || !onClose) return;
        const onKeyDown = (e: KeyboardEvent) => {
            if (e.key === "Escape") onClose();
        };
        window.addEventListener("keydown", onKeyDown);
        return () => window.removeEventListener("keydown", onKeyDown);
    }, [canDismiss, onClose]);

    const isRegisterMode = setupRequired || tab === "register";
    const isResetMode = !setupRequired && tab === "reset";

    const handleTabChange = (next: AuthTab) => {
        setTab(next);
        setError(null);
        setResetNotice(null);
    };

    const buildOAuthHref = (provider: "google" | "github"): string => {
        const params = new URLSearchParams();
        if (inviteToken) params.set("invite", inviteToken);
        const qs = params.toString();
        return `/api/auth/oauth/${provider}${qs ? `?${qs}` : ""}`;
    };

    const handleSubmit = async (e: FormEvent) => {
        e.preventDefault();
        setError(null);
        setResetNotice(null);

        if (isResetMode) {
            setSubmitting(true);
            try {
                if (resetToken.trim()) {
                    if (password.length < 8) {
                        setError(t("새 비밀번호는 최소 8자 이상이어야 합니다.", "New password must be at least 8 characters."));
                        return;
                    }
                    const res = await fetch("/api/auth/password-reset/confirm", {
                        method: "POST",
                        headers: {"content-type": "application/json"},
                        body: JSON.stringify({token: resetToken.trim(), newPassword: password}),
                    });
                    const data = await parseJsonSafe(res);
                    if (!res.ok) {
                        setError(data?.error || t("재설정 토큰이 유효하지 않습니다.", "Invalid or expired reset token."));
                        return;
                    }
                    setResetToken("");
                    setPassword("");
                    setTab("login");
                    setResetNotice(t("비밀번호가 변경되었습니다. 새 비밀번호로 로그인하세요.", "Password updated. Sign in with your new password."));
                } else {
                    const trimmedEmail = email.trim();
                    if (!trimmedEmail) {
                        setError(t("이메일 주소를 입력하세요.", "Please enter your email address."));
                        return;
                    }
                    const res = await fetch("/api/auth/password-reset/request", {
                        method: "POST",
                        headers: {"content-type": "application/json"},
                        body: JSON.stringify({email: trimmedEmail}),
                    });
                    const data = await parseJsonSafe(res);
                    if (!res.ok) {
                        setError(data?.error || t("재설정 이메일을 보낼 수 없습니다.", "Could not send reset email."));
                        return;
                    }
                    setResetNotice(
                        t(
                            "가입된 이메일이라면 비밀번호 재설정 링크를 발송했습니다.",
                            "If an account exists for that email, a reset link has been sent.",
                        ),
                    );
                }
            } catch {
                setError(t("서버에 연결할 수 없습니다.", "Cannot reach server."));
            } finally {
                setSubmitting(false);
            }
            return;
        }

        const trimmedEmail = email.trim();
        const trimmedName = name.trim();
        if (!trimmedEmail) {
            setError(t("이메일 주소를 입력하세요.", "Please enter your email address."));
            return;
        }
        if (isRegisterMode && !trimmedName) {
            setError(t("이름을 입력하세요.", "Please enter your name."));
            return;
        }
        if (password.length < 8) {
            setError(t("비밀번호는 최소 8자 이상이어야 합니다.", "Password must be at least 8 characters."));
            return;
        }

        setSubmitting(true);
        try {
            const endpoint = isRegisterMode ? "/api/auth/register" : "/api/auth/login";
            const body = isRegisterMode
                ? {
                      email: trimmedEmail,
                      password,
                      name: trimmedName,
                      ...(inviteToken ? {inviteToken} : {}),
                  }
                : {
                      email: trimmedEmail,
                      password,
                  };

            const res = await fetch(endpoint, {
                method: "POST",
                credentials: "include",
                headers: {"content-type": "application/json"},
                body: JSON.stringify(body),
            });
            const data = await parseJsonSafe(res);

            if (!res.ok) {
                const serverMsg = data?.error || data?.message;
                if (serverMsg) {
                    setError(serverMsg);
                } else if (res.status === 401) {
                    setError(t("이메일 또는 비밀번호가 올바르지 않습니다.", "Invalid email or password."));
                } else if (res.status === 409) {
                    setError(t("이미 등록된 이메일 주소입니다.", "An account with this email already exists."));
                } else {
                    setError(t("인증 요청을 처리할 수 없습니다.", "Unable to complete authentication."));
                }
                return;
            }

            if (!isRegisterMode && inviteToken) {
                try {
                    await fetch(`/api/invitations/${encodeURIComponent(inviteToken)}/accept`, {
                        method: "POST",
                        credentials: "include",
                    });
                } catch {
                    // Non-fatal: continue refreshing /api/auth/me
                }
            }

            let resolvedUser = data?.user ?? null;
            let resolvedWorkspaces: AuthWorkspaceItem[] = Array.isArray(data?.workspaces) ? data.workspaces : [];

            try {
                const meRes = await fetch("/api/auth/me", {credentials: "include"});
                if (meRes.ok) {
                    const meData = await parseJsonSafe(meRes);
                    if (meData?.user) {
                        resolvedUser = meData.user;
                    }
                    if (Array.isArray(meData?.workspaces)) {
                        resolvedWorkspaces = meData.workspaces;
                    }
                }
            } catch {
                // Fall back to direct login/register response payload
            }

            if (!resolvedUser) {
                setError(t("세션 정보를 확인할 수 없습니다. 다시 시도해 주세요.", "Could not verify session. Please retry."));
                return;
            }

            onAuthenticated({
                user: resolvedUser,
                workspaces: resolvedWorkspaces,
            });
        } catch {
            setError(t("서버에 연결할 수 없습니다. 네트워크 상태를 확인하세요.", "Cannot reach server. Check your connection."));
        } finally {
            setSubmitting(false);
        }
    };

    return (
        <div
            data-testid={fullScreen ? "auth-fullscreen-gate" : "auth-modal-backdrop"}
            style={fullScreen ? FULLSCREEN_STYLE : BACKDROP_STYLE}
            onClick={() => {
                if (canDismiss && onClose) onClose();
            }}
        >
            <div
                data-testid="auth-modal"
                role="dialog"
                aria-modal="true"
                aria-label={
                    setupRequired
                        ? t("관리자 계정 초기 설정", "First-Run Setup")
                        : isRegisterMode
                          ? t("회원가입", "Create Account")
                          : t("로그인", "Sign In")
                }
                style={MODAL_STYLE}
                onClick={e => e.stopPropagation()}
            >
                {/* Header */}
                <div
                    style={{
                        display: "flex",
                        alignItems: "flex-start",
                        justifyContent: "space-between",
                        padding: "16px 18px 14px",
                        borderBottom: "1px solid var(--ds-border)",
                        background: "var(--ds-bg-surface)",
                        gap: 10,
                    }}
                >
                    <div style={{display: "flex", alignItems: "center", gap: 10, minWidth: 0}}>
                        <span
                            style={{
                                width: 32,
                                height: 32,
                                borderRadius: "var(--ds-radius-sm)",
                                background: "var(--ds-primary)",
                                color: "var(--ds-primary-fg)",
                                display: "inline-flex",
                                alignItems: "center",
                                justifyContent: "center",
                                flexShrink: 0,
                            }}
                        >
                            {setupRequired ? <ShieldCheck size={16} /> : <Lock size={15} />}
                        </span>
                        <div style={{minWidth: 0}}>
                            <div style={{display: "flex", alignItems: "center", gap: 6, flexWrap: "wrap"}}>
                                <span
                                    style={{
                                        fontSize: 14.5,
                                        fontWeight: 600,
                                        letterSpacing: "-0.015em",
                                        color: "var(--ds-text)",
                                    }}
                                >
                                    {setupRequired
                                        ? t("관리자 계정 초기 설정", "First-Run Setup")
                                        : t("BaroCSS Office", "BaroCSS Office")}
                                </span>
                                {setupRequired && (
                                    <Badge tone="dark" mono>
                                        SETUP
                                    </Badge>
                                )}
                            </div>
                            <div
                                style={{
                                    fontSize: 11.5,
                                    color: "var(--ds-text-muted)",
                                    marginTop: 2,
                                    lineHeight: 1.4,
                                }}
                            >
                                {setupRequired
                                    ? t(
                                          "셀프호스팅 서버의 첫 관리자 계정을 생성합니다.",
                                          "Create the initial administrator account for this self-hosted server.",
                                      )
                                    : t(
                                          "워크스페이스 접근을 위해 계정에 인증하세요.",
                                          "Sign in to access your self-hosted workspaces.",
                                      )}
                            </div>
                        </div>
                    </div>
                    {canDismiss && onClose && (
                        <IconButton size="xs" onClick={onClose} aria-label={t("닫기", "Close")}>
                            <X size={14} />
                        </IconButton>
                    )}
                </div>

                {/* Body */}
                <form
                    onSubmit={handleSubmit}
                    style={{
                        padding: "16px 18px 18px",
                        background: "var(--ds-bg-canvas)",
                        display: "flex",
                        flexDirection: "column",
                        gap: 14,
                        overflowY: "auto",
                    }}
                >
                    {!setupRequired && signupAllowed && !isResetMode && (
                        <SegmentedControl
                            fullWidth
                            value={tab === "register" ? "register" : "login"}
                            onChange={next => handleTabChange(next)}
                            ariaLabel={t("인증 모드", "Authentication mode")}
                            options={[
                                {
                                    value: "login",
                                    label: t("로그인", "Sign In"),
                                    icon: <KeyRound size={11} />,
                                },
                                {
                                    value: "register",
                                    label: t("회원가입", "Sign Up"),
                                    icon: <UserPlus size={11} />,
                                },
                            ]}
                        />
                    )}

                    {!isResetMode && oauthProviders.length > 0 && (
                        <div style={{display: "flex", flexDirection: "column", gap: 8}} data-testid="auth-oauth-section">
                            {oauthProviders.includes("google") && (
                                <a
                                    href={buildOAuthHref("google")}
                                    data-testid="oauth-google-btn"
                                    style={{
                                        display: "flex",
                                        alignItems: "center",
                                        justifyContent: "center",
                                        gap: 9,
                                        height: 36,
                                        borderRadius: "var(--ds-radius-md)",
                                        border: "1px solid var(--ds-border)",
                                        background: "var(--ds-bg-surface)",
                                        color: "var(--ds-text)",
                                        fontSize: 13,
                                        fontWeight: 600,
                                        textDecoration: "none",
                                    }}
                                >
                                    <svg width="15" height="15" viewBox="0 0 24 24" aria-hidden="true">
                                        <path fill="#4285F4" d="M23.5 12.27c0-.85-.08-1.67-.22-2.45H12v4.64h6.46a5.52 5.52 0 0 1-2.4 3.62v3h3.88c2.27-2.09 3.56-5.17 3.56-8.81z" />
                                        <path fill="#34A853" d="M12 24c3.24 0 5.95-1.07 7.94-2.92l-3.88-3c-1.07.72-2.45 1.15-4.06 1.15-3.12 0-5.77-2.11-6.72-4.95H1.27v3.1A12 12 0 0 0 12 24z" />
                                        <path fill="#FBBC05" d="M5.28 14.28A7.2 7.2 0 0 1 4.9 12c0-.79.14-1.56.38-2.28v-3.1H1.27A12 12 0 0 0 0 12c0 1.94.46 3.77 1.27 5.38l4.01-3.1z" />
                                        <path fill="#EA4335" d="M12 4.77c1.76 0 3.34.61 4.58 1.8l3.44-3.44C17.95 1.19 15.24 0 12 0A12 12 0 0 0 1.27 6.62l4.01 3.1C6.23 6.88 8.88 4.77 12 4.77z" />
                                    </svg>
                                    {t("Google로 계속하기", "Continue with Google")}
                                </a>
                            )}
                            {oauthProviders.includes("github") && (
                                <a
                                    href={buildOAuthHref("github")}
                                    data-testid="oauth-github-btn"
                                    style={{
                                        display: "flex",
                                        alignItems: "center",
                                        justifyContent: "center",
                                        gap: 9,
                                        height: 36,
                                        borderRadius: "var(--ds-radius-md)",
                                        border: "1px solid var(--ds-border)",
                                        background: "var(--ds-bg-surface)",
                                        color: "var(--ds-text)",
                                        fontSize: 13,
                                        fontWeight: 600,
                                        textDecoration: "none",
                                    }}
                                >
                                    <svg width="15" height="15" viewBox="0 0 24 24" fill="currentColor" aria-hidden="true">
                                        <path d="M12 .5A11.5 11.5 0 0 0 .5 12a11.5 11.5 0 0 0 7.86 10.92c.58.1.79-.25.79-.55v-2.15c-3.2.7-3.87-1.35-3.87-1.35-.52-1.33-1.28-1.68-1.28-1.68-1.05-.72.08-.7.08-.7 1.16.08 1.77 1.19 1.77 1.19 1.03 1.77 2.7 1.26 3.36.96.1-.75.4-1.26.73-1.55-2.55-.29-5.24-1.28-5.24-5.68 0-1.25.45-2.28 1.18-3.08-.12-.29-.51-1.46.11-3.04 0 0 .97-.31 3.16 1.18a10.9 10.9 0 0 1 5.76 0c2.2-1.49 3.16-1.18 3.16-1.18.62 1.58.23 2.75.11 3.04.74.8 1.18 1.83 1.18 3.08 0 4.41-2.69 5.38-5.25 5.67.41.36.78 1.06.78 2.13v3.16c0 .31.21.66.8.55A11.5 11.5 0 0 0 23.5 12 11.5 11.5 0 0 0 12 .5z" />
                                    </svg>
                                    {t("GitHub로 계속하기", "Continue with GitHub")}
                                </a>
                            )}
                            <div style={{display: "flex", alignItems: "center", gap: 10, margin: "2px 0"}}>
                                <span style={{flex: 1, height: 1, background: "var(--ds-border)"}} />
                                <span style={{fontSize: 11, color: "var(--ds-text-muted)"}}>
                                    {t("또는 이메일로 계속", "or continue with email")}
                                </span>
                                <span style={{flex: 1, height: 1, background: "var(--ds-border)"}} />
                            </div>
                        </div>
                    )}

                    {inviteToken && (
                        <div
                            data-testid="auth-invite-banner"
                            style={{
                                display: "flex",
                                alignItems: "flex-start",
                                gap: 8,
                                padding: "9px 11px",
                                borderRadius: "var(--ds-radius-sm)",
                                border: "1px solid var(--ds-info-border)",
                                background: "var(--ds-info-bg)",
                                color: "var(--ds-info)",
                                fontSize: 12,
                                lineHeight: 1.45,
                            }}
                        >
                            <Mail size={14} style={{marginTop: 2, flexShrink: 0}} />
                            <span>
                                {t(
                                    "워크스페이스 초대가 감지되었습니다. 로그인 또는 가입 시 자동으로 합류합니다.",
                                    "Workspace invitation detected. You will automatically join upon signing in or registering.",
                                )}
                            </span>
                        </div>
                    )}

                    <div
                        style={{
                            background: "var(--ds-bg-surface)",
                            border: "1px solid var(--ds-border)",
                            borderRadius: "var(--ds-radius-md)",
                            padding: "14px",
                            display: "flex",
                            flexDirection: "column",
                            gap: 12,
                        }}
                    >
                        {isRegisterMode && (
                            <label style={{display: "flex", flexDirection: "column", gap: 5}}>
                                <span style={{fontSize: 11.5, fontWeight: 600, color: "var(--ds-text-secondary)"}}>
                                    {t("이름", "Name")}
                                </span>
                                <Input
                                    type="text"
                                    autoFocus
                                    autoComplete="name"
                                    required
                                    data-testid="auth-name-input"
                                    value={name}
                                    onChange={e => setName(e.target.value)}
                                    placeholder={t("예: 김지훈", "e.g. Alex Kim")}
                                    style={{width: "100%", boxSizing: "border-box"}}
                                />
                            </label>
                        )}

                        {!isResetMode && (
                            <label style={{display: "flex", flexDirection: "column", gap: 5}}>
                                <span style={{fontSize: 11.5, fontWeight: 600, color: "var(--ds-text-secondary)"}}>
                                    {t("이메일", "Email")}
                                </span>
                                <Input
                                    type="email"
                                    autoFocus={!isRegisterMode}
                                    autoComplete="email"
                                    required
                                    data-testid="auth-email-input"
                                    value={email}
                                    onChange={e => setEmail(e.target.value)}
                                    placeholder="name@company.com"
                                    style={{width: "100%", boxSizing: "border-box"}}
                                />
                            </label>
                        )}

                        {isResetMode && !resetToken && (
                            <label style={{display: "flex", flexDirection: "column", gap: 5}}>
                                <span style={{fontSize: 11.5, fontWeight: 600, color: "var(--ds-text-secondary)"}}>
                                    {t("가입된 이메일 주소", "Account Email")}
                                </span>
                                <Input
                                    type="email"
                                    autoFocus
                                    required
                                    data-testid="auth-reset-email-input"
                                    value={email}
                                    onChange={e => setEmail(e.target.value)}
                                    placeholder="name@company.com"
                                    style={{width: "100%", boxSizing: "border-box"}}
                                />
                            </label>
                        )}

                        {isResetMode && resetToken && (
                            <label style={{display: "flex", flexDirection: "column", gap: 5}}>
                                <span style={{fontSize: 11.5, fontWeight: 600, color: "var(--ds-text-secondary)"}}>
                                    {t("재설정 토큰", "Reset Token")}
                                </span>
                                <Input
                                    type="text"
                                    required
                                    value={resetToken}
                                    onChange={e => setResetToken(e.target.value)}
                                    style={{width: "100%", boxSizing: "border-box", fontFamily: "monospace"}}
                                />
                            </label>
                        )}

                        {(!isResetMode || Boolean(resetToken)) && (
                            <label style={{display: "flex", flexDirection: "column", gap: 5}}>
                                <div
                                    style={{
                                        display: "flex",
                                        alignItems: "center",
                                        justifyContent: "space-between",
                                        gap: 6,
                                    }}
                                >
                                    <span style={{fontSize: 11.5, fontWeight: 600, color: "var(--ds-text-secondary)"}}>
                                        {isResetMode ? t("새 비밀번호", "New Password") : t("비밀번호", "Password")}
                                    </span>
                                    {!setupRequired && !isRegisterMode && !isResetMode ? (
                                        <button
                                            type="button"
                                            data-testid="auth-forgot-password-btn"
                                            onClick={() => handleTabChange("reset")}
                                            style={{
                                                border: "none",
                                                background: "transparent",
                                                padding: 0,
                                                fontSize: 11,
                                                color: "var(--ds-primary)",
                                                cursor: "pointer",
                                            }}
                                        >
                                            {t("비밀번호 재설정", "Forgot password?")}
                                        </button>
                                    ) : (
                                        <span style={{fontSize: 10.5, color: "var(--ds-text-muted)"}}>
                                            {t("최소 8자 이상", "Min 8 characters")}
                                        </span>
                                    )}
                                </div>
                                <Input
                                    type="password"
                                    autoComplete={isRegisterMode || isResetMode ? "new-password" : "current-password"}
                                    required
                                    minLength={8}
                                    data-testid="auth-password-input"
                                    value={password}
                                    onChange={e => setPassword(e.target.value)}
                                    placeholder="••••••••"
                                    style={{width: "100%", boxSizing: "border-box"}}
                                />
                            </label>
                        )}
                    </div>

                    {resetNotice && (
                        <div
                            data-testid="auth-reset-notice"
                            style={{
                                padding: "8px 10px",
                                borderRadius: "var(--ds-radius-sm)",
                                border: "1px solid var(--ds-info-border)",
                                background: "var(--ds-info-bg)",
                                color: "var(--ds-info)",
                                fontSize: 12,
                                lineHeight: 1.4,
                            }}
                        >
                            {resetNotice}
                        </div>
                    )}

                    {error && (
                        <div
                            role="alert"
                            data-testid="auth-error"
                            style={{
                                display: "flex",
                                alignItems: "flex-start",
                                gap: 7,
                                padding: "8px 10px",
                                borderRadius: "var(--ds-radius-sm)",
                                border: "1px solid var(--ds-danger-border)",
                                background: "var(--ds-danger-bg)",
                                color: "var(--ds-danger)",
                                fontSize: 12,
                                lineHeight: 1.4,
                            }}
                        >
                            <AlertCircle size={14} style={{marginTop: 1, flexShrink: 0}} />
                            <span>{error}</span>
                        </div>
                    )}

                    <Button
                        type="submit"
                        variant="primary"
                        size="md"
                        disabled={submitting}
                        data-testid="auth-submit-btn"
                        style={{width: "100%"}}
                    >
                        {submitting
                            ? t("처리 중...", "Please wait...")
                            : isResetMode
                              ? resetToken
                                  ? t("새 비밀번호 저장", "Save New Password")
                                  : t("재설정 이메일 발송", "Send Reset Email")
                              : setupRequired
                                ? t("관리자 계정 생성 및 시작", "Create Admin Account")
                                : isRegisterMode
                                  ? t("회원가입", "Create Account")
                                  : t("로그인", "Sign In")}
                    </Button>
                    {isResetMode && (
                        <button
                            type="button"
                            onClick={() => handleTabChange("login")}
                            style={{
                                border: "none",
                                background: "transparent",
                                fontSize: 12,
                                color: "var(--ds-text-muted)",
                                cursor: "pointer",
                                alignSelf: "center",
                            }}
                        >
                            {t("← 로그인으로 돌아가기", "← Back to Sign In")}
                        </button>
                    )}
                </form>
            </div>
        </div>
    );
}

export default AuthModal;
