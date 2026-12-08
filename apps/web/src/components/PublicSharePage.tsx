import {useEffect, useState} from "react";
import {
    ArrowUpRight,
    Check,
    Clock,
    Copy,
    Download,
    Eye,
    Globe,
    Image as ImageIcon,
    Lock,
    Sparkles,
    ZoomIn,
    ZoomOut,
} from "lucide-react";
import {useLocale} from "../lib/i18n.ts";
import {Badge, Button} from "../ui/index.tsx";

export interface PublicSharePageProps {
    token: string;
    onOpenWorkspace: () => void;
}

interface PublicSharePayload {
    share: {
        id: string;
        token: string;
        workspaceId: string;
        workspaceName: string;
        unitId: string;
        title: string;
        kind: string;
        expiresAt: string | null;
        viewCount: number;
        createdAt: string;
    };
    ogImageUrl: string;
    preview: {
        unitId: string;
        kind: string;
        width: number;
        height: number;
        svg: string;
    };
}

export function PublicSharePage({token, onOpenWorkspace}: PublicSharePageProps) {
    const {t} = useLocale();
    const [loading, setLoading] = useState(true);
    const [errorState, setErrorState] = useState<{status: number; message: string} | null>(null);
    const [data, setData] = useState<PublicSharePayload | null>(null);
    const [zoom, setZoom] = useState<number>(100);
    const [viewMode, setViewMode] = useState<"live" | "og">("live");
    const [copied, setCopied] = useState(false);

    useEffect(() => {
        let cancelled = false;
        setLoading(true);
        setErrorState(null);
        fetch(`/api/share/${encodeURIComponent(token)}`)
            .then(async res => {
                const body = (await res.json().catch(() => null)) as
                    | (PublicSharePayload & {error?: string})
                    | null;
                if (cancelled) return;
                if (!res.ok || !body || !body.share) {
                    setErrorState({
                        status: res.status,
                        message:
                            body?.error ||
                            (res.status === 410
                                ? t("만료된 공유 링크입니다.", "This share link has expired.")
                                : t("공유 링크를 찾을 수 없거나 취소되었습니다.", "Share link not found or revoked.")),
                    });
                    setData(null);
                    return;
                }
                setData(body);
            })
            .catch(() => {
                if (!cancelled) {
                    setErrorState({
                        status: 0,
                        message: t("공유 문서를 불러오지 못했습니다.", "Could not load shared preview."),
                    });
                }
            })
            .finally(() => {
                if (!cancelled) setLoading(false);
            });
        return () => {
            cancelled = true;
        };
    }, [token, t]);

    const handleCopyUrl = () => {
        void navigator.clipboard?.writeText(window.location.href);
        setCopied(true);
        window.setTimeout(() => setCopied(false), 1800);
    };

    const handleDownloadSvg = () => {
        if (!data) return;
        const blob = new Blob([data.preview.svg], {type: "image/svg+xml;charset=utf-8"});
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url;
        a.download = `${data.share.unitId}-preview.svg`;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        URL.revokeObjectURL(url);
    };

    return (
        <div
            data-testid="public-share-page"
            style={{
                minHeight: "100vh",
                background: "var(--ds-bg-canvas, #f4f4f5)",
                color: "var(--ds-text, #09090b)",
                fontFamily: "var(--ds-font-sans, system-ui, sans-serif)",
                display: "flex",
                flexDirection: "column",
            }}
        >
            {/* Top Bar */}
            <header
                style={{
                    position: "sticky",
                    top: 0,
                    zIndex: 20,
                    background: "var(--ds-bg-surface, #ffffff)",
                    borderBottom: "1px solid var(--ds-border, #e4e4e7)",
                    padding: "10px 20px",
                    display: "flex",
                    alignItems: "center",
                    justifyContent: "space-between",
                    gap: 12,
                    flexWrap: "wrap",
                }}
            >
                <div style={{display: "flex", alignItems: "center", gap: 10, minWidth: 0}}>
                    <span
                        style={{
                            width: 28,
                            height: 28,
                            borderRadius: 7,
                            background: "#2563eb",
                            color: "#fff",
                            display: "inline-flex",
                            alignItems: "center",
                            justifyContent: "center",
                            fontWeight: 800,
                            fontSize: 14,
                            flexShrink: 0,
                        }}
                    >
                        B
                    </span>
                    <div style={{minWidth: 0}}>
                        <div style={{display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap"}}>
                            <strong
                                data-testid="public-share-title"
                                style={{
                                    fontSize: 14,
                                    fontWeight: 700,
                                    whiteSpace: "nowrap",
                                    overflow: "hidden",
                                    textOverflow: "ellipsis",
                                    maxWidth: 360,
                                }}
                            >
                                {data?.share.title ?? t("공개 공유 문서", "Public Shared Document")}
                            </strong>
                            {data && (
                                <Badge tone="neutral">
                                    {(data.preview.kind || data.share.kind).toUpperCase()}
                                </Badge>
                            )}
                            <Badge tone="success" dot>
                                <Globe size={11} style={{marginRight: 3}} />
                                {t("읽기 전용 공개 링크", "Public Read-Only")}
                            </Badge>
                        </div>
                        {data && (
                            <div
                                style={{
                                    display: "flex",
                                    alignItems: "center",
                                    gap: 10,
                                    fontSize: 11.5,
                                    color: "var(--ds-text-muted, #71717a)",
                                    marginTop: 2,
                                }}
                            >
                                <span>{data.share.workspaceName}</span>
                                <span>·</span>
                                <span style={{display: "inline-flex", alignItems: "center", gap: 4}}>
                                    <Eye size={11} />
                                    {t(`조회 ${data.share.viewCount}회`, `${data.share.viewCount} views`)}
                                </span>
                                {data.share.expiresAt && (
                                    <>
                                        <span>·</span>
                                        <span style={{display: "inline-flex", alignItems: "center", gap: 4}}>
                                            <Clock size={11} />
                                            {t("만료", "Expires")}{" "}
                                            {new Date(data.share.expiresAt).toLocaleDateString()}
                                        </span>
                                    </>
                                )}
                            </div>
                        )}
                    </div>
                </div>

                <div style={{display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap"}}>
                    {data && (
                        <>
                            <Button
                                variant={viewMode === "live" ? "primary" : "secondary"}
                                size="sm"
                                onClick={() => setViewMode("live")}
                                data-testid="share-mode-live"
                            >
                                {t("라이브 프리뷰", "Live Preview")}
                            </Button>
                            <Button
                                variant={viewMode === "og" ? "primary" : "secondary"}
                                size="sm"
                                onClick={() => setViewMode("og")}
                                data-testid="share-mode-og"
                            >
                                <ImageIcon size={13} />
                                {t("OG 카드", "OG Card")}
                            </Button>
                            <Button variant="secondary" size="sm" onClick={handleCopyUrl} data-testid="share-copy-url">
                                {copied ? <Check size={13} /> : <Copy size={13} />}
                                {copied ? t("복사됨", "Copied") : t("링크 복사", "Copy Link")}
                            </Button>
                            <Button variant="secondary" size="sm" onClick={handleDownloadSvg}>
                                <Download size={13} />
                                SVG
                            </Button>
                        </>
                    )}
                    <Button variant="primary" size="sm" onClick={onOpenWorkspace} data-testid="share-open-app-cta">
                        <Sparkles size={13} />
                        {t("BaroCSS Office 시작하기", "Try BaroCSS Office")}
                        <ArrowUpRight size={13} />
                    </Button>
                </div>
            </header>

            {/* Main Content */}
            <main
                style={{
                    flex: 1,
                    maxWidth: 1180,
                    width: "100%",
                    margin: "0 auto",
                    padding: "24px 20px 40px",
                    boxSizing: "border-box",
                }}
            >
                {loading && (
                    <div
                        style={{
                            padding: 64,
                            textAlign: "center",
                            color: "var(--ds-text-muted, #71717a)",
                            fontSize: 14,
                        }}
                    >
                        {t("공유된 라이브 프리뷰를 렌더링하는 중...", "Rendering live shared preview...")}
                    </div>
                )}

                {!loading && errorState && (
                    <div
                        data-testid="public-share-error"
                        style={{
                            maxWidth: 480,
                            margin: "64px auto",
                            padding: 28,
                            borderRadius: 14,
                            background: "var(--ds-bg-surface, #ffffff)",
                            border: "1px solid var(--ds-border, #e4e4e7)",
                            textAlign: "center",
                            display: "flex",
                            flexDirection: "column",
                            alignItems: "center",
                            gap: 12,
                        }}
                    >
                        <Lock size={28} style={{color: "var(--ds-text-muted, #71717a)"}} />
                        <h1 style={{margin: 0, fontSize: 18, fontWeight: 700}}>
                            {errorState.status === 410
                                ? t("만료된 공유 링크", "Expired Share Link")
                                : t("공유 링크를 열 수 없습니다", "Share Link Unavailable")}
                        </h1>
                        <p style={{margin: 0, fontSize: 13.5, color: "var(--ds-text-muted, #71717a)", lineHeight: 1.5}}>
                            {errorState.message}
                        </p>
                        <Button variant="primary" size="sm" onClick={onOpenWorkspace}>
                            {t("BaroCSS Office 홈으로 이동", "Go to BaroCSS Office")}
                        </Button>
                    </div>
                )}

                {!loading && data && viewMode === "live" && (
                    <div style={{display: "flex", flexDirection: "column", gap: 12}}>
                        <div style={{display: "flex", alignItems: "center", justifyContent: "space-between", gap: 8}}>
                            <span style={{fontSize: 12, color: "var(--ds-text-muted, #71717a)"}}>
                                {t(
                                    "office.renderPreview() 헤드리스 벡터 엔진으로 실시간 생성된 읽기 전용 프리뷰입니다.",
                                    "Live read-only vector preview rendered by office.renderPreview().",
                                )}
                            </span>
                            <div style={{display: "flex", alignItems: "center", gap: 6}}>
                                <Button
                                    variant="secondary"
                                    size="xs"
                                    onClick={() => setZoom(z => Math.max(60, z - 15))}
                                    aria-label="Zoom out"
                                >
                                    <ZoomOut size={12} />
                                </Button>
                                <span style={{fontSize: 12, fontFamily: "var(--ds-font-mono)", minWidth: 42, textAlign: "center"}}>
                                    {zoom}%
                                </span>
                                <Button
                                    variant="secondary"
                                    size="xs"
                                    onClick={() => setZoom(z => Math.min(160, z + 15))}
                                    aria-label="Zoom in"
                                >
                                    <ZoomIn size={12} />
                                </Button>
                            </div>
                        </div>

                        <div
                            data-testid="public-share-svg-stage"
                            style={{
                                background: "var(--ds-bg-surface, #ffffff)",
                                border: "1px solid var(--ds-border, #e4e4e7)",
                                borderRadius: 14,
                                padding: 20,
                                boxShadow: "0 8px 30px rgba(0,0,0,0.04)",
                                overflow: "auto",
                            }}
                        >
                            <div
                                style={{
                                    width: `${zoom}%`,
                                    margin: "0 auto",
                                    transition: "width 120ms ease",
                                }}
                                dangerouslySetInnerHTML={{__html: data.preview.svg}}
                            />
                        </div>
                    </div>
                )}

                {!loading && data && viewMode === "og" && (
                    <div
                        data-testid="public-share-og-stage"
                        style={{
                            display: "flex",
                            flexDirection: "column",
                            alignItems: "center",
                            gap: 12,
                        }}
                    >
                        <div style={{fontSize: 12.5, color: "var(--ds-text-muted, #71717a)"}}>
                            {t(
                                "Slack · X(Twitter) · Discord 링크 공유 시 자동으로 표시되는 1200×630 OpenGraph 카드입니다.",
                                "1200×630 OpenGraph preview card automatically unfurled on Slack, X, and Discord.",
                            )}
                        </div>
                        <img
                            src={data.ogImageUrl}
                            alt={`${data.share.title} OpenGraph card`}
                            style={{
                                width: "100%",
                                maxWidth: 960,
                                borderRadius: 14,
                                border: "1px solid var(--ds-border, #e4e4e7)",
                                boxShadow: "0 12px 36px rgba(0,0,0,0.12)",
                            }}
                        />
                    </div>
                )}
            </main>
        </div>
    );
}

export default PublicSharePage;
