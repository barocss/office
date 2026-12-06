import {useEffect, useMemo, useState} from "react";
import {ExternalLink, Layers, Plus, RefreshCw, X} from "lucide-react";
import type {Workspace} from "@barocss/office-core";
import {createOffice} from "@barocss/office-sdk";
import {seedNonDocStarter} from "../lib/non-doc-seed.ts";

export interface LiveDomainEmbedTrayProps {
    workspace: Workspace;
    hostUnitId: string;
    hostKind: "doc" | "slide";
    onOpenUnit: (kind: string, unitId: string) => void;
    onMutated?: () => void;
}

interface EmbedCatalogItem {
    kind: "workflow" | "flags" | "api" | "timeline" | "diagram" | "dashboard" | "design" | "issue" | "schedule";
    unitId: string;
    label: string;
}

const EMBED_CATALOG: EmbedCatalogItem[] = [
    {kind: "diagram", unitId: "diag-system-arch", label: "시스템 아키텍처 다이어그램"},
    {kind: "workflow", unitId: "wf-ci-pipeline", label: "CI/CD 배포 파이프라인"},
    {kind: "dashboard", unitId: "dash-exec-kpi", label: "실시간 KPI 대시보드"},
    {kind: "schedule", unitId: "schedule-release", label: "릴리즈 마스터 일정표"},
    {kind: "issue", unitId: "issue-sprint-q4", label: "Q4 스프린트 이슈 보드"},
    {kind: "flags", unitId: "flags-release", label: "릴리즈 Feature Flags"},
    {kind: "api", unitId: "api-gateway", label: "Core API 스펙 (OpenAPI 3.1)"},
    {kind: "design", unitId: "design-ui-kit", label: "UI 디자인 시스템 캔버스"},
    {kind: "timeline", unitId: "tl-product-launch", label: "제품 런칭 영상 타임라인"},
];

const STORAGE_PREFIX = "barocss_office_live_embeds_v1:";

function loadPinnedIds(hostUnitId: string): string[] {
    if (typeof window === "undefined") return [];
    try {
        const raw = window.localStorage.getItem(`${STORAGE_PREFIX}${hostUnitId}`);
        if (!raw) return [];
        const parsed = JSON.parse(raw);
        return Array.isArray(parsed) ? parsed.filter((x): x is string => typeof x === "string") : [];
    } catch {
        return [];
    }
}

function savePinnedIds(hostUnitId: string, ids: string[]): void {
    if (typeof window === "undefined") return;
    try {
        window.localStorage.setItem(`${STORAGE_PREFIX}${hostUnitId}`, JSON.stringify(ids));
    } catch {
        // Ignore storage errors
    }
}

export function LiveDomainEmbedTray({
    workspace,
    hostUnitId,
    hostKind,
    onOpenUnit,
    onMutated,
}: LiveDomainEmbedTrayProps) {
    const [pinnedIds, setPinnedIds] = useState<string[]>(() => loadPinnedIds(hostUnitId));
    const [pickerOpen, setPickerOpen] = useState(false);
    const [rev, setRev] = useState(0);

    useEffect(() => {
        setPinnedIds(loadPinnedIds(hostUnitId));
    }, [hostUnitId]);

    useEffect(() => {
        return workspace.subscribeMeta(() => setRev(r => r + 1));
    }, [workspace]);

    // Also auto-detect {{embed:unitId}} tokens written inside the host DocUnit
    const inlineTokenIds = useMemo(() => {
        if (hostKind !== "doc") return [];
        try {
            const text = createOffice(workspace).doc(hostUnitId).readText();
            const found = [...text.matchAll(/\{\{\s*embed:([a-zA-Z0-9_-]+)\s*\}\}/g)].map(m => m[1]);
            return [...new Set(found)];
        } catch {
            return [];
        }
    }, [workspace, hostUnitId, hostKind, rev]);

    const activeEmbedIds = useMemo(
        () => [...new Set([...inlineTokenIds, ...pinnedIds])],
        [inlineTokenIds, pinnedIds],
    );

    const handleAttach = (item: EmbedCatalogItem) => {
        if (!workspace.listUnits().some(u => u.id === item.unitId)) {
            workspace.createUnit({
                id: item.unitId,
                kind: item.kind,
                title: item.label,
            });
            seedNonDocStarter(workspace, item.kind, item.unitId, item.label);
            onMutated?.();
        }
        const next = pinnedIds.includes(item.unitId) ? pinnedIds : [...pinnedIds, item.unitId];
        setPinnedIds(next);
        savePinnedIds(hostUnitId, next);
        setPickerOpen(false);
        setRev(r => r + 1);
    };

    const handleDetach = (unitId: string) => {
        const next = pinnedIds.filter(id => id !== unitId);
        setPinnedIds(next);
        savePinnedIds(hostUnitId, next);
    };

    const renderedEmbeds = useMemo(() => {
        const office = createOffice(workspace);
        return activeEmbedIds.map(unitId => {
            const meta = workspace.listUnits().find(u => u.id === unitId);
            const catalog = EMBED_CATALOG.find(c => c.unitId === unitId);
            let svg = "";
            try {
                if (meta) {
                    svg = office.renderPreview(unitId, {showLintOverlay: false}).svg;
                }
            } catch {
                svg = "";
            }
            return {
                unitId,
                kind: meta?.kind ?? catalog?.kind ?? "diagram",
                title: meta?.title ?? catalog?.label ?? unitId,
                svg,
                isPinned: pinnedIds.includes(unitId),
            };
        });
    }, [workspace, activeEmbedIds, pinnedIds, rev]);

    return (
        <div
            data-testid="live-embed-tray"
            style={{
                borderBottom: "1px solid var(--ds-border)",
                background: "var(--ds-bg-surface)",
                padding: "6px 14px",
                display: "flex",
                flexDirection: "column",
                gap: 8,
                fontFamily: "var(--ds-font-sans)",
            }}
        >
            <div style={{display: "flex", alignItems: "center", justifyContent: "space-between", gap: 8, flexWrap: "wrap"}}>
                <div style={{display: "flex", alignItems: "center", gap: 7, fontSize: 12}}>
                    <Layers size={13} style={{color: "var(--ds-text-secondary)"}} />
                    <strong style={{fontSize: 12, color: "var(--ds-text)"}}>Live Domain SVG Embeds</strong>
                    <span style={{fontSize: 11, color: "var(--ds-text-muted)"}}>
                        {renderedEmbeds.length > 0
                            ? `${renderedEmbeds.length}개 라이브 연동 중`
                            : "다이어그램·워크플로우·대시보드를 문서/슬라이드에 라이브 임베드"}
                    </span>
                </div>
                <div style={{display: "inline-flex", alignItems: "center", gap: 6, position: "relative"}}>
                    {renderedEmbeds.length > 0 && (
                        <button
                            type="button"
                            onClick={() => setRev(r => r + 1)}
                            style={{
                                display: "inline-flex",
                                alignItems: "center",
                                gap: 4,
                                padding: "3px 8px",
                                borderRadius: 6,
                                border: "1px solid var(--ds-border)",
                                background: "var(--ds-bg-canvas)",
                                color: "var(--ds-text-secondary)",
                                fontSize: 11.5,
                                cursor: "pointer",
                            }}
                            title="라이브 SVG 새로고침"
                        >
                            <RefreshCw size={11} /> 새로고침
                        </button>
                    )}
                    <button
                        type="button"
                        data-testid="live-embed-picker-btn"
                        onClick={() => setPickerOpen(v => !v)}
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 4,
                            padding: "4px 9px",
                            borderRadius: 6,
                            border: "1px solid var(--ds-border)",
                            background: pickerOpen ? "var(--ds-primary)" : "var(--ds-bg-canvas)",
                            color: pickerOpen ? "var(--ds-primary-fg)" : "var(--ds-text)",
                            fontSize: 11.5,
                            fontWeight: 600,
                            cursor: "pointer",
                        }}
                    >
                        <Plus size={12} /> 라이브 도메인 임베드
                    </button>

                    {pickerOpen && (
                        <div
                            data-testid="live-embed-picker-menu"
                            style={{
                                position: "absolute",
                                right: 0,
                                top: "calc(100% + 6px)",
                                zIndex: 400,
                                width: 290,
                                background: "var(--ds-bg-surface)",
                                border: "1px solid var(--ds-border)",
                                borderRadius: 10,
                                boxShadow: "0 12px 30px rgba(0,0,0,0.14)",
                                padding: 6,
                                display: "flex",
                                flexDirection: "column",
                                gap: 2,
                            }}
                        >
                            {EMBED_CATALOG.map(item => (
                                <button
                                    key={item.unitId}
                                    type="button"
                                    data-testid={`live-embed-option-${item.kind}`}
                                    onClick={() => handleAttach(item)}
                                    style={{
                                        display: "flex",
                                        alignItems: "center",
                                        justifyContent: "space-between",
                                        gap: 8,
                                        padding: "6px 9px",
                                        borderRadius: 6,
                                        border: "none",
                                        background: "transparent",
                                        color: "var(--ds-text)",
                                        fontSize: 12,
                                        textAlign: "left",
                                        cursor: "pointer",
                                    }}
                                >
                                    <span>{item.label}</span>
                                    <code style={{fontSize: 10.5, color: "var(--ds-text-muted)"}}>{item.kind}</code>
                                </button>
                            ))}
                        </div>
                    )}
                </div>
            </div>

            {renderedEmbeds.length > 0 && (
                <div
                    style={{
                        display: "grid",
                        gridTemplateColumns: "repeat(auto-fit, minmax(320px, 1fr))",
                        gap: 10,
                        paddingBottom: 4,
                    }}
                >
                    {renderedEmbeds.map(emb => (
                        <div
                            key={emb.unitId}
                            data-testid={`live-embed-card-${emb.unitId}`}
                            style={{
                                border: "1px solid var(--ds-border)",
                                borderRadius: 9,
                                background: "var(--ds-bg-canvas)",
                                overflow: "hidden",
                                display: "flex",
                                flexDirection: "column",
                            }}
                        >
                            <div
                                style={{
                                    display: "flex",
                                    alignItems: "center",
                                    justifyContent: "space-between",
                                    padding: "6px 10px",
                                    borderBottom: "1px solid var(--ds-border)",
                                    background: "var(--ds-bg-surface)",
                                    fontSize: 11.5,
                                }}
                            >
                                <div style={{display: "flex", alignItems: "center", gap: 6}}>
                                    <code style={{fontSize: 10, padding: "1px 5px", borderRadius: 4, background: "var(--ds-bg-subtle)", fontWeight: 700}}>
                                        {emb.kind.toUpperCase()}
                                    </code>
                                    <strong style={{fontSize: 12}}>{emb.title}</strong>
                                </div>
                                <div style={{display: "inline-flex", alignItems: "center", gap: 5}}>
                                    <button
                                        type="button"
                                        data-testid={`live-embed-open-${emb.unitId}`}
                                        onClick={() => onOpenUnit(emb.kind, emb.unitId)}
                                        style={{
                                            display: "inline-flex",
                                            alignItems: "center",
                                            gap: 3,
                                            padding: "2px 6px",
                                            borderRadius: 5,
                                            border: "1px solid var(--ds-border)",
                                            background: "var(--ds-bg-canvas)",
                                            color: "var(--ds-text)",
                                            fontSize: 11,
                                            cursor: "pointer",
                                        }}
                                    >
                                        원본 열기 <ExternalLink size={10} />
                                    </button>
                                    {emb.isPinned && (
                                        <button
                                            type="button"
                                            onClick={() => handleDetach(emb.unitId)}
                                            aria-label="임베드 제거"
                                            style={{border: "none", background: "transparent", color: "var(--ds-text-muted)", cursor: "pointer"}}
                                        >
                                            <X size={12} />
                                        </button>
                                    )}
                                </div>
                            </div>
                            <div style={{padding: 10, background: "#ffffff", display: "flex", justifyContent: "center"}}>
                                {emb.svg ? (
                                    <img
                                        src={`data:image/svg+xml;charset=utf-8,${encodeURIComponent(emb.svg)}`}
                                        alt={`${emb.title} live SVG embed`}
                                        style={{maxWidth: "100%", maxHeight: 200, height: "auto"}}
                                    />
                                ) : (
                                    <span style={{fontSize: 11.5, color: "var(--ds-text-muted)"}}>SVG 프리뷰를 준비 중입니다...</span>
                                )}
                            </div>
                        </div>
                    ))}
                </div>
            )}
        </div>
    );
}
