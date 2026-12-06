import {useEffect, useMemo, useState} from "react";
import {AlertTriangle, CheckCircle2, Code2, Download, Layers, Plus, Sliders, Trash2} from "lucide-react";
import type {DocUnit, Workspace} from "@barocss/office-core";
import {createOffice} from "@barocss/office-sdk";
import {NonDocStageActions} from "./NonDocStageActions.tsx";
import type {DesignLayerKind, DesignLayerRecord} from "@barocss/office-sdk";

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
    const [selectedLayerId, setSelectedLayerId] = useState<string | null>(null);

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
    const selectedLayer = useMemo(
        () => spec.layers.find(l => l.id === selectedLayerId) ?? null,
        [spec.layers, selectedLayerId],
    );

    const updateSelectedLayer = (patch: Partial<DesignLayerRecord>) => {
        if (!selectedLayer) return;
        design.addLayer({
            id: selectedLayer.id,
            frameId: selectedLayer.frameId,
            kind: selectedLayer.kind,
            name: patch.name ?? selectedLayer.name,
            x: patch.x ?? selectedLayer.x,
            y: patch.y ?? selectedLayer.y,
            width: patch.width ?? selectedLayer.width,
            height: patch.height ?? selectedLayer.height,
            fill: patch.fill ?? selectedLayer.fill,
            stroke: patch.stroke ?? selectedLayer.stroke,
            text: patch.text ?? selectedLayer.text,
            radius: patch.radius ?? selectedLayer.radius,
            opacity: patch.opacity ?? selectedLayer.opacity,
        });
        bump();
    };

    const handleDownloadFrameSvg = (frameId: string, name: string) => {
        const svg = design.exportSvg();
        const blob = new Blob([svg], {type: "image/svg+xml;charset=utf-8"});
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url;
        a.download = `${name.toLowerCase().replace(/[^a-z0-9]+/g, "-") || frameId}.svg`;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        URL.revokeObjectURL(url);
    };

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
                                            <div style={{display: "inline-flex", alignItems: "center", gap: 6}}>
                                                <button
                                                    type="button"
                                                    data-testid={`design-export-frame-svg-${frame.id}`}
                                                    onClick={() => handleDownloadFrameSvg(frame.id, frame.name)}
                                                    style={{display: "inline-flex", alignItems: "center", gap: 3, border: "1px solid var(--ds-border)", borderRadius: 5, padding: "2px 6px", background: "var(--ds-bg-surface)", color: "var(--ds-text)", fontSize: 11, cursor: "pointer"}}
                                                    title="프레임 SVG 다운로드"
                                                >
                                                    <Download size={10} /> SVG
                                                </button>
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
                                        </div>
                                        <div
                                            onClick={() => setSelectedLayerId(null)}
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
                                            {frameLayers.map(layer => {
                                                const isSelected = layer.id === selectedLayerId;
                                                return (
                                                    <div
                                                        key={layer.id}
                                                        data-testid={`design-layer-${layer.id}`}
                                                        onClick={e => {
                                                            e.stopPropagation();
                                                            setSelectedLayerId(layer.id);
                                                        }}
                                                        style={{
                                                            position: "absolute",
                                                            left: layer.x,
                                                            top: layer.y,
                                                            width: layer.width,
                                                            height: layer.height,
                                                            borderRadius: layer.radius,
                                                            background: layer.fill,
                                                            border: isSelected ? "2px solid #2563eb" : `1px solid ${layer.stroke}`,
                                                            boxShadow: isSelected ? "0 0 0 3px rgba(37, 99, 235, 0.18)" : undefined,
                                                            opacity: layer.opacity,
                                                            color: layer.kind === "button" ? "#ffffff" : "#18181b",
                                                            display: "flex",
                                                            alignItems: "center",
                                                            justifyContent: "space-between",
                                                            padding: "0 10px",
                                                            fontSize: 12.5,
                                                            fontWeight: layer.kind === "button" || layer.kind === "text" ? 600 : 500,
                                                            boxSizing: "border-box",
                                                            cursor: "pointer",
                                                        }}
                                                    >
                                                        <span style={{overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap"}}>
                                                            {layer.text || layer.name}
                                                        </span>
                                                        <button
                                                            type="button"
                                                            onClick={e => {
                                                                e.stopPropagation();
                                                                if (selectedLayerId === layer.id) setSelectedLayerId(null);
                                                                design.removeLayer(layer.id);
                                                                bump();
                                                            }}
                                                            style={{border: "none", background: "transparent", color: "inherit", opacity: 0.65, cursor: "pointer"}}
                                                            title="레이어 삭제"
                                                        >
                                                            ×
                                                        </button>
                                                    </div>
                                                );
                                            })}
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
                    {selectedLayer && (
                        <div
                            data-testid="design-layer-inspector"
                            style={{
                                padding: 10,
                                borderRadius: 8,
                                border: "1px solid #2563eb",
                                background: "var(--ds-bg-canvas)",
                                display: "flex",
                                flexDirection: "column",
                                gap: 8,
                            }}
                        >
                            <div style={{display: "flex", alignItems: "center", justifyContent: "space-between"}}>
                                <span style={{display: "inline-flex", alignItems: "center", gap: 5, fontWeight: 700, fontSize: 12, color: "#2563eb"}}>
                                    <Sliders size={12} /> 선택 레이어: {selectedLayer.name}
                                </span>
                                <code style={{fontSize: 10.5, color: "var(--ds-text-muted)"}}>{selectedLayer.kind}</code>
                            </div>
                            <input
                                data-testid="design-inspector-text"
                                value={selectedLayer.text}
                                onChange={e => updateSelectedLayer({text: e.target.value})}
                                placeholder="레이어 텍스트"
                                style={{padding: "5px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-surface)", color: "var(--ds-text)", fontSize: 12}}
                            />
                            <div style={{display: "grid", gridTemplateColumns: "minmax(0, 1fr) minmax(0, 1fr)", gap: 6}}>
                                <label style={{display: "flex", flexDirection: "column", gap: 2, fontSize: 11, color: "var(--ds-text-muted)", minWidth: 0}}>
                                    X
                                    <input
                                        type="number"
                                        value={selectedLayer.x}
                                        onChange={e => updateSelectedLayer({x: Number(e.target.value) || 0})}
                                        style={{width: "100%", boxSizing: "border-box", padding: "4px 6px", borderRadius: 5, border: "1px solid var(--ds-border)", background: "var(--ds-bg-surface)", color: "var(--ds-text)", fontSize: 12}}
                                    />
                                </label>
                                <label style={{display: "flex", flexDirection: "column", gap: 2, fontSize: 11, color: "var(--ds-text-muted)", minWidth: 0}}>
                                    Y
                                    <input
                                        type="number"
                                        value={selectedLayer.y}
                                        onChange={e => updateSelectedLayer({y: Number(e.target.value) || 0})}
                                        style={{width: "100%", boxSizing: "border-box", padding: "4px 6px", borderRadius: 5, border: "1px solid var(--ds-border)", background: "var(--ds-bg-surface)", color: "var(--ds-text)", fontSize: 12}}
                                    />
                                </label>
                                <label style={{display: "flex", flexDirection: "column", gap: 2, fontSize: 11, color: "var(--ds-text-muted)", minWidth: 0}}>
                                    Width
                                    <input
                                        type="number"
                                        min={24}
                                        value={selectedLayer.width}
                                        onChange={e => updateSelectedLayer({width: Math.max(24, Number(e.target.value) || 24)})}
                                        style={{width: "100%", boxSizing: "border-box", padding: "4px 6px", borderRadius: 5, border: "1px solid var(--ds-border)", background: "var(--ds-bg-surface)", color: "var(--ds-text)", fontSize: 12}}
                                    />
                                </label>
                                <label style={{display: "flex", flexDirection: "column", gap: 2, fontSize: 11, color: "var(--ds-text-muted)", minWidth: 0}}>
                                    Radius
                                    <input
                                        data-testid="design-inspector-radius"
                                        type="number"
                                        min={0}
                                        max={48}
                                        value={selectedLayer.radius}
                                        onChange={e => updateSelectedLayer({radius: Math.max(0, Number(e.target.value) || 0)})}
                                        style={{width: "100%", boxSizing: "border-box", padding: "4px 6px", borderRadius: 5, border: "1px solid var(--ds-border)", background: "var(--ds-bg-surface)", color: "var(--ds-text)", fontSize: 12}}
                                    />
                                </label>
                            </div>
                            <div style={{display: "flex", alignItems: "center", gap: 6}}>
                                <input
                                    type="color"
                                    value={selectedLayer.fill.startsWith("#") && selectedLayer.fill.length === 7 ? selectedLayer.fill : "#18181b"}
                                    onChange={e => updateSelectedLayer({fill: e.target.value})}
                                    style={{width: 28, height: 24, padding: 0, border: "1px solid var(--ds-border)", borderRadius: 4, cursor: "pointer"}}
                                />
                                <input
                                    data-testid="design-inspector-fill"
                                    value={selectedLayer.fill}
                                    onChange={e => updateSelectedLayer({fill: e.target.value})}
                                    style={{flex: 1, padding: "4px 6px", borderRadius: 5, border: "1px solid var(--ds-border)", background: "var(--ds-bg-surface)", color: "var(--ds-text)", fontSize: 11.5, fontFamily: "monospace"}}
                                />
                            </div>
                            {spec.tokens.length > 0 && (
                                <div style={{display: "flex", flexWrap: "wrap", gap: 4}}>
                                    {spec.tokens.map(tok => (
                                        <button
                                            key={tok.id}
                                            type="button"
                                            data-testid={`design-apply-token-${tok.name}`}
                                            onClick={() => updateSelectedLayer({fill: tok.value})}
                                            style={{display: "inline-flex", alignItems: "center", gap: 4, padding: "2px 6px", borderRadius: 999, border: "1px solid var(--ds-border)", background: "var(--ds-bg-surface)", color: "var(--ds-text)", fontSize: 10.5, cursor: "pointer"}}
                                            title={`Apply ${tok.name} (${tok.value})`}
                                        >
                                            <span style={{width: 8, height: 8, borderRadius: 999, background: tok.value}} />
                                            {tok.name}
                                        </button>
                                    ))}
                                </div>
                            )}
                        </div>
                    )}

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
