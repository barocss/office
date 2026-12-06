import {useEffect, useMemo, useState} from "react";
import {AlertTriangle, CheckCircle2, Copy, Globe, Plus, Shield} from "lucide-react";
import type {DocUnit, Workspace} from "@barocss/office-core";
import {createOffice} from "@barocss/office-sdk";
import {NonDocStageActions} from "./NonDocStageActions.tsx";
import type {ApiAuthScheme, ApiHttpMethod} from "@barocss/office-sdk";

export interface ApiSpecStageProps {
    workspace: Workspace;
    unit: DocUnit;
    onMutated?: () => void;
}

const METHOD_COLORS: Record<ApiHttpMethod, {bg: string; fg: string}> = {
    GET: {bg: "#eff6ff", fg: "#2563eb"},
    POST: {bg: "#ecfdf5", fg: "#059669"},
    PUT: {bg: "#fffbeb", fg: "#d97706"},
    PATCH: {bg: "#f5f3ff", fg: "#7c3aed"},
    DELETE: {bg: "#fef2f2", fg: "#dc2626"},
};

export default function ApiSpecStage({workspace, unit, onMutated}: ApiSpecStageProps) {
    const [rev, setRev] = useState(0);
    const [method, setMethod] = useState<ApiHttpMethod>("GET");
    const [path, setPath] = useState("/v1/");
    const [summary, setSummary] = useState("");
    const [auth, setAuth] = useState<ApiAuthScheme>("bearer");
    const [copiedOpenApi, setCopiedOpenApi] = useState(false);

    useEffect(() => {
        const unsub = unit.client.subscribe({
            update: () => setRev(r => r + 1),
        });
        return unsub;
    }, [unit]);

    const api = useMemo(() => createOffice(workspace).api(unit.id), [workspace, unit.id, rev]);
    const spec = useMemo(() => api.getSpec(), [api, rev]);
    const lint = useMemo(() => api.lint(), [api, rev]);
    const openApiJson = useMemo(() => JSON.stringify(api.exportOpenApi(), null, 2), [api, rev]);

    const bump = () => {
        setRev(r => r + 1);
        onMutated?.();
    };

    const handleAddEndpoint = () => {
        if (!path.trim()) return;
        api.upsertEndpoint({
            method,
            path: path.trim(),
            summary: summary.trim(),
            auth,
        });
        setPath("/v1/");
        setSummary("");
        bump();
    };

    return (
        <div
            data-testid="api-spec-stage"
            style={{
                flex: 1,
                minHeight: 0,
                display: "flex",
                flexDirection: "column",
                background: "var(--ds-bg-canvas)",
                color: "var(--ds-text)",
                fontFamily: "var(--ds-font-sans)",
            }}
        >
            {/* Header */}
            <div
                style={{
                    display: "flex",
                    alignItems: "center",
                    justifyContent: "space-between",
                    padding: "10px 16px",
                    borderBottom: "1px solid var(--ds-border)",
                    background: "var(--ds-bg-surface)",
                }}
            >
                <div style={{display: "flex", alignItems: "center", gap: 10}}>
                    <Globe size={16} />
                    <strong style={{fontSize: 14}}>{spec.header.title}</strong>
                    <code style={{fontSize: 11.5, padding: "2px 6px", borderRadius: 4, background: "var(--ds-bg-subtle)"}}>
                        v{spec.header.version}
                    </code>
                    <span style={{fontSize: 12, color: "var(--ds-text-muted)"}}>{spec.header.baseUrl}</span>
                </div>
                <div style={{display: "flex", alignItems: "center", gap: 8, fontSize: 12}}>
                    <NonDocStageActions
                        workspace={workspace}
                        unitId={unit.id}
                        exportLabel="OpenAPI"
                        exportFilename={`${unit.id}-openapi.json`}
                        exportMime="application/json;charset=utf-8"
                        getExportText={() => JSON.stringify(api.exportOpenApi(), null, 2)}
                    />
                    <span
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 4,
                            padding: "3px 8px",
                            borderRadius: 999,
                            border: "1px solid var(--ds-border)",
                            color: lint.ok ? "#059669" : "#dc2626",
                            fontWeight: 600,
                        }}
                    >
                        {lint.ok ? <CheckCircle2 size={13} /> : <AlertTriangle size={13} />}
                        {lint.ok ? "OpenAPI 3.1 Valid" : `Errors: ${lint.errorCount}`}
                    </span>
                    <span style={{color: "var(--ds-text-muted)"}}>{spec.endpoints.length} endpoints</span>
                </div>
            </div>

            {/* Body */}
            <div style={{flex: 1, minHeight: 0, display: "flex", overflow: "hidden"}}>
                {/* Endpoints Editor */}
                <div style={{flex: 1, minWidth: 0, overflow: "auto", padding: 16}}>
                    <div
                        style={{
                            display: "grid",
                            gridTemplateColumns: "92px 1.4fr 1.6fr 100px auto",
                            gap: 8,
                            marginBottom: 14,
                            padding: 12,
                            borderRadius: 8,
                            border: "1px solid var(--ds-border)",
                            background: "var(--ds-bg-surface)",
                        }}
                    >
                        <select
                            value={method}
                            onChange={e => setMethod(e.target.value as ApiHttpMethod)}
                            style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)", fontWeight: 700, fontSize: 12}}
                        >
                            <option value="GET">GET</option>
                            <option value="POST">POST</option>
                            <option value="PUT">PUT</option>
                            <option value="PATCH">PATCH</option>
                            <option value="DELETE">DELETE</option>
                        </select>
                        <input
                            value={path}
                            onChange={e => setPath(e.target.value)}
                            placeholder="/v1/projects/{id}"
                            style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)", fontFamily: "ui-monospace, SFMono-Regular, Menlo, monospace", fontSize: 12}}
                        />
                        <input
                            value={summary}
                            onChange={e => setSummary(e.target.value)}
                            placeholder="엔드포인트 요약"
                            style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)", fontSize: 12}}
                        />
                        <select
                            value={auth}
                            onChange={e => setAuth(e.target.value as ApiAuthScheme)}
                            style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)", fontSize: 12}}
                        >
                            <option value="bearer">bearer</option>
                            <option value="apiKey">apiKey</option>
                            <option value="oauth2">oauth2</option>
                            <option value="none">none</option>
                        </select>
                        <button
                            type="button"
                            onClick={handleAddEndpoint}
                            style={{
                                display: "inline-flex",
                                alignItems: "center",
                                gap: 5,
                                padding: "6px 12px",
                                borderRadius: 6,
                                border: "none",
                                background: "var(--ds-primary)",
                                color: "var(--ds-primary-fg)",
                                fontWeight: 600,
                                fontSize: 12,
                                cursor: "pointer",
                            }}
                        >
                            <Plus size={13} /> 추가
                        </button>
                    </div>

                    <div style={{display: "flex", flexDirection: "column", gap: 8}}>
                        {spec.endpoints.length === 0 ? (
                            <div style={{padding: 24, textAlign: "center", color: "var(--ds-text-muted)", fontSize: 13}}>
                                아직 등록된 API 엔드포인트가 없습니다. 위에서 첫 엔드포인트를 추가하세요.
                            </div>
                        ) : (
                            spec.endpoints.map(ep => {
                                const badge = METHOD_COLORS[ep.method] ?? METHOD_COLORS.GET;
                                return (
                                    <div
                                        key={ep.id}
                                        style={{
                                            padding: "10px 12px",
                                            borderRadius: 8,
                                            border: "1px solid var(--ds-border)",
                                            background: "var(--ds-bg-surface)",
                                            display: "flex",
                                            alignItems: "center",
                                            justifyContent: "space-between",
                                            gap: 10,
                                        }}
                                    >
                                        <div style={{display: "flex", alignItems: "center", gap: 10, minWidth: 0}}>
                                            <span
                                                style={{
                                                    padding: "3px 8px",
                                                    borderRadius: 5,
                                                    background: badge.bg,
                                                    color: badge.fg,
                                                    fontWeight: 700,
                                                    fontSize: 11,
                                                    fontFamily: "ui-monospace, SFMono-Regular, Menlo, monospace",
                                                }}
                                            >
                                                {ep.method}
                                            </span>
                                            <code style={{fontWeight: 600, fontSize: 13}}>{ep.path}</code>
                                            <span style={{fontSize: 12, color: "var(--ds-text-muted)"}}>{ep.summary}</span>
                                        </div>
                                        <span
                                            style={{
                                                display: "inline-flex",
                                                alignItems: "center",
                                                gap: 4,
                                                fontSize: 11,
                                                padding: "2px 7px",
                                                borderRadius: 999,
                                                border: "1px solid var(--ds-border)",
                                                color: ep.auth === "none" ? "#d97706" : "var(--ds-text-muted)",
                                            }}
                                        >
                                            <Shield size={11} /> {ep.auth}
                                        </span>
                                    </div>
                                );
                            })
                        )}
                    </div>
                </div>

                {/* Right Panel: OpenAPI 3.1.0 Preview + Lint */}
                <aside
                    style={{
                        width: 340,
                        flexShrink: 0,
                        borderLeft: "1px solid var(--ds-border)",
                        background: "var(--ds-bg-surface)",
                        padding: 14,
                        overflowY: "auto",
                        display: "flex",
                        flexDirection: "column",
                        gap: 14,
                        fontSize: 12.5,
                    }}
                >
                    <section>
                        <div style={{fontWeight: 700, fontSize: 12, marginBottom: 6}}>
                            Lint 진단 ({lint.issues.length})
                        </div>
                        {lint.issues.length === 0 ? (
                            <div style={{fontSize: 11.5, color: "#059669"}}>✓ 중복 라우트·경로·인증 이슈 없음</div>
                        ) : (
                            <div style={{display: "flex", flexDirection: "column", gap: 5}}>
                                {lint.issues.map((iss, i) => (
                                    <div
                                        key={i}
                                        style={{
                                            padding: "6px 8px",
                                            borderRadius: 6,
                                            border: `1px solid ${iss.severity === "error" ? "#fecaca" : "#fde68a"}`,
                                            background: iss.severity === "error" ? "#fef2f2" : "#fffbeb",
                                            fontSize: 11,
                                            color: "#18181b",
                                        }}
                                    >
                                        <strong>{iss.code}</strong> · {iss.message}
                                    </div>
                                ))}
                            </div>
                        )}
                    </section>

                    <section style={{borderTop: "1px solid var(--ds-border)", paddingTop: 12, flex: 1, display: "flex", flexDirection: "column"}}>
                        <div style={{display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 6}}>
                            <span style={{fontWeight: 700, fontSize: 12}}>OpenAPI 3.1.0 JSON</span>
                            <button
                                type="button"
                                onClick={() => {
                                    void navigator.clipboard?.writeText(openApiJson);
                                    setCopiedOpenApi(true);
                                    setTimeout(() => setCopiedOpenApi(false), 1500);
                                }}
                                style={{
                                    display: "inline-flex",
                                    alignItems: "center",
                                    gap: 4,
                                    padding: "3px 7px",
                                    borderRadius: 5,
                                    border: "1px solid var(--ds-border)",
                                    background: "var(--ds-bg-canvas)",
                                    color: "var(--ds-text)",
                                    fontSize: 11,
                                    cursor: "pointer",
                                }}
                            >
                                <Copy size={11} /> {copiedOpenApi ? "복사됨" : "복사"}
                            </button>
                        </div>
                        <pre
                            style={{
                                margin: 0,
                                padding: 8,
                                borderRadius: 6,
                                border: "1px solid var(--ds-border)",
                                background: "var(--ds-bg-canvas)",
                                fontSize: 11,
                                fontFamily: "ui-monospace, SFMono-Regular, Menlo, monospace",
                                overflow: "auto",
                                flex: 1,
                                minHeight: 220,
                            }}
                        >
                            {openApiJson}
                        </pre>
                    </section>
                </aside>
            </div>
        </div>
    );
}
