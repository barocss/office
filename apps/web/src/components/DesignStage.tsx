import {useEffect, useMemo, useState} from "react";
import {AlertTriangle, CheckCircle2, Code2, Layers, Plus, Trash2} from "lucide-react";
import type {DocUnit, Workspace} from "@barocss/office-core";
import {createOffice} from "@barocss/office-sdk";
import {NonDocStageActions} from "./NonDocStageActions.tsx";
import type {DesignLayerKind} from "@barocss/office-sdk";

export interface DesignStageProps {
    workspace: Workspace;
    unit: DocUnit;
    onMutated?: () => void;
}

export default function DesignStage({workspace, unit, onMutated}: DesignStageProps) {
    const [rev, setRev] = useState(0);
    const [frameName, setFrameName] = useState("");
    const [layerName, setLayerName] = useState("");
    const [layerKind, setLayerKind] = useState<DesignLayerKind>("button");
    const [targetFrameId, setTargetFrameId] = useState("");
    const [tokenName, setTokenName] = useState("");
    const [tokenValue, setTokenValue] = useState("#2563eb");
    const [showCss, setShowCss] = useState(false);

    useEffect(() => {
        const unsub = unit.client.subscribe({
            update: () => setRev(r => r + 1),
        });
        return unsub;
    }, [unit]);

    const design = useMemo(() => createOffice(workspace).design(unit.id), [workspace, unit.id, rev]);
    const spec = useMemo(() => design.getSpec(), [design, rev]);
    const lint = useMemo(() => design.lint(), [design, rev]);
    const cssTokens = useMemo(() => design.exportCssTokens(), [design, rev]);

    const activeFrameId = targetFrameId || spec.frames[0]?.id || "";

    const bump = () => {
        setRev(r => r + 1);
        onMutated?.();
    };

    const handleAddFrame = () => {
        const created = design.addFrame({
            name: frameName.trim() || `Frame ${spec.frames.length + 1}`,
            width: 390,
            height: 540,
        });
        setFrameName("");
        setTargetFrameId(created.id);
        bump();
    };

    const handleAddLayer = () => {
        const fId = activeFrameId || design.addFrame({name: "Main Frame"}).id;
        design.addLayer({
            frameId: fId,
            kind: layerKind,
            name: layerName.trim() || `New ${layerKind}`,
            text: layerName.trim() || `New ${layerKind}`,
        });
        setLayerName("");
        bump();
    };

    const handleAddToken = () => {
        if (!tokenName.trim()) return;
        design.upsertToken({
            name: tokenName.trim().startsWith("--") ? tokenName.trim() : `--${tokenName.trim()}`,
            category: "color",
            value: tokenValue.trim() || "#2563eb",
        });
        setTokenName("");
        bump();
    };

    return (
        <div
            data-testid="design-stage"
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
                    <Layers size={16} />
                    <strong style={{fontSize: 14}}>{spec.header.title}</strong>
                    <span style={{fontSize: 12, color: "var(--ds-text-muted)"}}>
                        {spec.frames.length} frames · {spec.layers.length} layers · {spec.tokens.length} tokens
                    </span>
                </div>
                <div style={{display: "flex", alignItems: "center", gap: 8}}>
                    <NonDocStageActions
                        workspace={workspace}
                        unitId={unit.id}
                        exportLabel="CSS"
                        exportFilename={`${unit.id}-tokens.css`}
                        exportMime="text/css;charset=utf-8"
                        getExportText={() => design.exportCssTokens()}
                    />
                    <button
                        type="button"
                        onClick={() => setShowCss(v => !v)}
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 5,
                            padding: "4px 10px",
                            borderRadius: 6,
                            border: "1px solid var(--ds-border)",
                            background: showCss ? "var(--ds-primary)" : "var(--ds-bg-canvas)",
                            color: showCss ? "var(--ds-primary-fg)" : "var(--ds-text)",
                            fontSize: 12,
                            fontWeight: 600,
                            cursor: "pointer",
                        }}
                    >
                        <Code2 size={13} /> CSS Tokens
                    </button>
                    <span
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 4,
                            padding: "3px 8px",
                            borderRadius: 999,
                            border: "1px solid var(--ds-border)",
                            color: lint.ok ? "#059669" : "#dc2626",
                            fontSize: 12,
                            fontWeight: 600,
                        }}
                    >
                        {lint.ok ? <CheckCircle2 size={13} /> : <AlertTriangle size={13} />}
                        {lint.ok ? "Canvas OK" : `Issues: ${lint.errorCount + lint.warningCount}`}
                    </span>
                </div>
            </div>

            {/* Main */}
            <div style={{flex: 1, minHeight: 0, display: "flex", overflow: "hidden"}}>
                {/* Canvas */}
                <div style={{flex: 1, minWidth: 0, overflow: "auto", padding: 20, background: "var(--ds-bg-canvas)"}}>
                    {showCss ? (
                        <pre
                            style={{
                                margin: 0,
                                padding: 16,
                                borderRadius: 10,
                                border: "1px solid var(--ds-border)",
                                background: "var(--ds-bg-surface)",
                                fontFamily: "var(--ds-font-mono)",
                                fontSize: 12.5,
                                lineHeight: 1.6,
                            }}
                        >
                            {cssTokens}
                        </pre>
                    ) : (
                        <div style={{display: "flex", flexWrap: "wrap", gap: 24, alignItems: "flex-start"}}>
                            {spec.frames.map(frame => {
                                const frameLayers = spec.layers.filter(l => l.frameId === frame.id);
                                return (
                                    <div key={frame.id} style={{display: "flex", flexDirection: "column", gap: 6}}>
                                        <div style={{display: "flex", justifyContent: "space-between", alignItems: "center", fontSize: 12, color: "var(--ds-text-muted)"}}>
                                            <span style={{fontWeight: 600}}>{frame.name} ({frame.width}×{frame.height})</span>
                                            <button
                                                type="button"
                                                onClick={() => {
                                                    design.removeFrame(frame.id);
                                                    bump();
                                                }}
                                                style={{border: "none", background: "transparent", color: "var(--ds-text-muted)", cursor: "pointer"}}
                                                title="프레임 삭제"
                                            >
                                                <Trash2 size={12} />
                                            </button>
                                        </div>
                                        <div
                                            style={{
                                                position: "relative",
                                                width: Math.min(frame.width, 460),
                                                height: Math.min(frame.height, 560),
                                                borderRadius: 12,
                                                border: "1px solid var(--ds-border)",
                                                background: frame.background,
                                                boxShadow: "0 4px 16px rgba(0,0,0,0.06)",
                                                overflow: "hidden",
                                            }}
                                        >
                                            {frameLayers.map(layer => (
                                                <div
                                                    key={layer.id}
                                                    style={{
                                                        position: "absolute",
                                                        left: layer.x,
                                                        top: layer.y,
                                                        width: layer.width,
                                                        height: layer.height,
                                                        borderRadius: layer.radius,
                                                        background: layer.fill,
                                                        border: `1px solid ${layer.stroke}`,
                                                        opacity: layer.opacity,
                                                        color: layer.kind === "button" ? "#ffffff" : "#18181b",
                                                        display: "flex",
                                                        alignItems: "center",
                                                        justifyContent: "space-between",
                                                        padding: "0 10px",
                                                        fontSize: 12.5,
                                                        fontWeight: layer.kind === "button" || layer.kind === "text" ? 600 : 500,
                                                        boxSizing: "border-box",
                                                    }}
                                                >
                                                    <span style={{overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap"}}>
                                                        {layer.text || layer.name}
                                                    </span>
                                                    <button
                                                        type="button"
                                                        onClick={() => {
                                                            design.removeLayer(layer.id);
                                                            bump();
                                                        }}
                                                        style={{border: "none", background: "transparent", color: "inherit", opacity: 0.65, cursor: "pointer"}}
                                                        title="레이어 삭제"
                                                    >
                                                        ×
                                                    </button>
                                                </div>
                                            ))}
                                        </div>
                                    </div>
                                );
                            })}
                        </div>
                    )}
                </div>

                {/* Right Inspector */}
                <aside
                    style={{
                        width: 290,
                        flexShrink: 0,
                        borderLeft: "1px solid var(--ds-border)",
                        background: "var(--ds-bg-surface)",
                        padding: 14,
                        overflowY: "auto",
                        display: "flex",
                        flexDirection: "column",
                        gap: 12,
                        fontSize: 12.5,
                    }}
                >
                    <div style={{fontWeight: 700, fontSize: 12}}>프레임 추가</div>
                    <div style={{display: "flex", gap: 6}}>
                        <input
                            value={frameName}
                            onChange={e => setFrameName(e.target.value)}
                            placeholder="예: Mobile Home"
                            style={{flex: 1, padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                        />
                        <button
                            type="button"
                            aria-label="프레임 추가"
                            onClick={handleAddFrame}
                            style={{padding: "6px 10px", borderRadius: 6, border: "none", background: "var(--ds-primary)", color: "var(--ds-primary-fg)", fontWeight: 600, cursor: "pointer"}}
                        >
                            <Plus size={13} />
                        </button>
                    </div>

                    <div style={{fontWeight: 700, fontSize: 12, marginTop: 4}}>레이어 추가</div>
                    <select
                        value={activeFrameId}
                        onChange={e => setTargetFrameId(e.target.value)}
                        style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                    >
                        {spec.frames.map(f => (
                            <option key={f.id} value={f.id}>{f.name}</option>
                        ))}
                    </select>
                    <select
                        value={layerKind}
                        onChange={e => setLayerKind(e.target.value as DesignLayerKind)}
                        style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                    >
                        <option value="button">Button</option>
                        <option value="card">Card</option>
                        <option value="input">Input</option>
                        <option value="text">Text</option>
                        <option value="rect">Rectangle</option>
                        <option value="image">Image Box</option>
                    </select>
                    <input
                        value={layerName}
                        onChange={e => setLayerName(e.target.value)}
                        placeholder="레이어 텍스트 (예: 시작하기)"
                        style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                    />
                    <button
                        type="button"
                        onClick={handleAddLayer}
                        style={{display: "inline-flex", alignItems: "center", justifyContent: "center", gap: 5, padding: "7px 10px", borderRadius: 6, border: "none", background: "var(--ds-primary)", color: "var(--ds-primary-fg)", fontWeight: 600, cursor: "pointer"}}
                    >
                        <Plus size={13} /> 레이어 추가
                    </button>

                    <div style={{fontWeight: 700, fontSize: 12, marginTop: 8}}>디자인 토큰</div>
                    <div style={{display: "flex", flexDirection: "column", gap: 6}}>
                        {spec.tokens.map(t => (
                            <div key={t.id} style={{display: "flex", alignItems: "center", justifyContent: "space-between", padding: "5px 8px", borderRadius: 6, border: "1px solid var(--ds-border)"}}>
                                <code style={{fontSize: 11.5}}>{t.name}</code>
                                <span style={{display: "inline-flex", alignItems: "center", gap: 6, fontSize: 11.5}}>
                                    <span style={{width: 12, height: 12, borderRadius: 3, background: t.value, border: "1px solid var(--ds-border)"}} />
                                    {t.value}
                                </span>
                            </div>
                        ))}
                        <div style={{display: "flex", gap: 6}}>
                            <input
                                value={tokenName}
                                onChange={e => setTokenName(e.target.value)}
                                placeholder="--color-accent"
                                style={{flex: 1, padding: "5px 7px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)", fontSize: 12}}
                            />
                            <input
                                value={tokenValue}
                                onChange={e => setTokenValue(e.target.value)}
                                style={{width: 74, padding: "5px 7px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)", fontSize: 12}}
                            />
                            <button
                                type="button"
                                onClick={handleAddToken}
                                style={{padding: "5px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)", cursor: "pointer"}}
                            >
                                +
                            </button>
                        </div>
                    </div>
                </aside>
            </div>
        </div>
    );
}
