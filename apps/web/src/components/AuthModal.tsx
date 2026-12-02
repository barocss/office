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
    inviteToken?: string | null;
    canDismiss?: boolean;
    fullScreen?: boolean;
    onAuthenticated: (payload: {user: AuthUser; workspaces: AuthWorkspaceItem[]}) => void;
    onClose?: () => void;
}

type AuthTab = "login" | "register";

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
    inviteToken,
    canDismiss = false,
    fullScreen = false,
    onAuthenticated,
    onClose,
}: AuthModalProps) {
    const {t} = useLocale();
    const signupAllowed = setupRequired || allowSignup || Boolean(inviteToken);
    const [tab, setTab] = useState<AuthTab>(setupRequired ? "register" : "login");
    const [name, setName] = useState("");
    const [email, setEmail] = useState("");
    const [password, setPassword] = useState("");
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

    const handleTabChange = (next: AuthTab) => {
        setTab(next);
        setError(null);
    };

    const handleSubmit = async (e: FormEvent) => {
        e.preventDefault();
        setError(null);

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
                    {!setupRequired && signupAllowed && (
                        <SegmentedControl
                            fullWidth
                            value={tab}
                            onChange={handleTabChange}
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
                                    {t("비밀번호", "Password")}
                                </span>
                                <span style={{fontSize: 10.5, color: "var(--ds-text-muted)"}}>
                                    {t("최소 8자 이상", "Min 8 characters")}
                                </span>
                            </div>
                            <Input
                                type="password"
                                autoComplete={isRegisterMode ? "new-password" : "current-password"}
                                required
                                minLength={8}
                                data-testid="auth-password-input"
                                value={password}
                                onChange={e => setPassword(e.target.value)}
                                placeholder="••••••••"
                                style={{width: "100%", boxSizing: "border-box"}}
                            />
                        </label>
                    </div>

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
                            : setupRequired
                              ? t("관리자 계정 생성 및 시작", "Create Admin Account")
                              : isRegisterMode
                                ? t("회원가입", "Create Account")
                                : t("로그인", "Sign In")}
                    </Button>
                </form>
            </div>
        </div>
    );
}

export default AuthModal;
