import {useEffect, useMemo, useState} from "react";
import {AlertTriangle, CheckCircle2, Copy, GitBranch, Network, Plus, Trash2} from "lucide-react";
import type {DocUnit, Workspace} from "@barocss/office-core";
import {createOffice} from "@barocss/office-sdk";
import {NonDocStageActions} from "./NonDocStageActions.tsx";
import type {DiagramDirection, DiagramEdgeStyle, DiagramNodeShape, DiagramType} from "@barocss/office-sdk";

export interface DiagramStageProps {
    workspace: Workspace;
    unit: DocUnit;
    onMutated?: () => void;
}

export default function DiagramStage({workspace, unit, onMutated}: DiagramStageProps) {
    const [rev, setRev] = useState(0);
    const [selectedNodeId, setSelectedNodeId] = useState<string | null>(null);
    const [nodeLabel, setNodeLabel] = useState("");
    const [nodeShape, setNodeShape] = useState<DiagramNodeShape>("box");
    const [edgeFrom, setEdgeFrom] = useState("");
    const [edgeTo, setEdgeTo] = useState("");
    const [edgeLabel, setEdgeLabel] = useState("");
    const [edgeStyle, setEdgeStyle] = useState<DiagramEdgeStyle>("solid");
    const [copiedMermaid, setCopiedMermaid] = useState(false);

    useEffect(() => {
        const unsub = unit.client.subscribe({
            update: () => setRev(r => r + 1),
        });
        return unsub;
    }, [unit]);

    const diag = useMemo(() => createOffice(workspace).diagram(unit.id), [workspace, unit.id, rev]);
    const spec = useMemo(() => diag.getSpec(), [diag, rev]);
    const lint = useMemo(() => diag.lint(), [diag, rev]);
    const mermaid = useMemo(() => diag.exportMermaid(), [diag, rev]);

    const nodeById = useMemo(() => new Map(spec.nodes.map(n => [n.id, n])), [spec.nodes]);

    const bump = () => {
        setRev(r => r + 1);
        onMutated?.();
    };

    const handleAddNode = () => {
        const label = nodeLabel.trim() || "Component";
        const added = diag.addNode({label, shape: nodeShape});
        setSelectedNodeId(added.id);
        setNodeLabel("");
        bump();
    };

    const handleConnect = () => {
        if (!edgeFrom || !edgeTo || edgeFrom === edgeTo) return;
        diag.connect({
            fromNodeId: edgeFrom,
            toNodeId: edgeTo,
            ...(edgeLabel.trim() ? {label: edgeLabel.trim()} : {}),
            style: edgeStyle,
        });
        setEdgeLabel("");
        bump();
    };

    return (
        <div
            data-testid="diagram-stage"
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
                    <Network size={16} />
                    <strong style={{fontSize: 14}}>{spec.header.title}</strong>
                    <select
                        value={spec.header.diagramType}
                        onChange={e => {
                            diag.setHeader({diagramType: e.target.value as DiagramType});
                            bump();
                        }}
                        style={{fontSize: 12, padding: "3px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                    >
                        <option value="architecture">Architecture</option>
                        <option value="flowchart">Flowchart</option>
                        <option value="sequence">Sequence</option>
                        <option value="erd">ERD</option>
                    </select>
                    <select
                        value={spec.header.direction}
                        onChange={e => {
                            diag.setHeader({direction: e.target.value as DiagramDirection});
                            bump();
                        }}
                        style={{fontSize: 12, padding: "3px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                    >
                        <option value="LR">Left → Right</option>
                        <option value="TB">Top → Bottom</option>
                    </select>
                </div>
                <div style={{display: "flex", alignItems: "center", gap: 8, fontSize: 12}}>
                    <NonDocStageActions
                        workspace={workspace}
                        unitId={unit.id}
                        exportLabel="Mermaid"
                        exportFilename={`${unit.id}.mmd`}
                        exportMime="text/plain;charset=utf-8"
                        getExportText={() => diag.exportMermaid()}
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
                        {lint.ok ? "Diagram Valid" : `Errors: ${lint.errorCount}`}
                    </span>
                    <span style={{color: "var(--ds-text-muted)"}}>
                        {spec.nodes.length} nodes · {spec.edges.length} edges
                    </span>
                </div>
            </div>

            {/* Body */}
            <div style={{flex: 1, minHeight: 0, display: "flex", overflow: "hidden"}}>
                <div style={{flex: 1, minWidth: 0, overflow: "auto", padding: 16}}>
                    <svg
                        width={Math.max(820, ...spec.nodes.map(n => n.x + 220))}
                        height={Math.max(460, ...spec.nodes.map(n => n.y + 130))}
                        style={{
                            background: "var(--ds-bg-surface)",
                            border: "1px solid var(--ds-border)",
                            borderRadius: 10,
                            display: "block",
                        }}
                    >
                        <defs>
                            <marker id="diag-arrow" markerWidth="10" markerHeight="10" refX="8" refY="3" orient="auto">
                                <path d="M0,0 L0,6 L9,3 z" fill="#52525b" />
                            </marker>
                        </defs>
                        {spec.edges.map(edge => {
                            const from = nodeById.get(edge.fromNodeId);
                            const to = nodeById.get(edge.toNodeId);
                            if (!from || !to) return null;
                            const x1 = from.x + 170;
                            const y1 = from.y + 32;
                            const x2 = to.x;
                            const y2 = to.y + 32;
                            const midX = (x1 + x2) / 2;
                            return (
                                <g key={edge.id}>
                                    <path
                                        d={`M ${x1} ${y1} C ${midX} ${y1}, ${midX} ${y2}, ${x2} ${y2}`}
                                        fill="none"
                                        stroke="#52525b"
                                        strokeWidth={1.8}
                                        strokeDasharray={edge.style === "dashed" ? "6 4" : undefined}
                                        markerEnd="url(#diag-arrow)"
                                    />
                                    {edge.label && (
                                        <text x={midX} y={(y1 + y2) / 2 - 6} textAnchor="middle" fontSize={11} fill="#52525b">
                                            {edge.label}
                                        </text>
                                    )}
                                </g>
                            );
                        })}
                        {spec.nodes.map(node => {
                            const isSelected = selectedNodeId === node.id;
                            const rx = node.shape === "rounded" || node.shape === "cylinder" ? 18 : 8;
                            return (
                                <g
                                    key={node.id}
                                    transform={`translate(${node.x}, ${node.y})`}
                                    onClick={() => setSelectedNodeId(node.id)}
                                    style={{cursor: "pointer"}}
                                >
                                    <rect
                                        width={170}
                                        height={64}
                                        rx={rx}
                                        fill={node.fill}
                                        stroke={isSelected ? "#09090b" : node.stroke}
                                        strokeWidth={isSelected ? 2.5 : 1.5}
                                    />
                                    <text x={12} y={22} fontSize={10} fontWeight={700} fill="#71717a">
                                        {node.shape.toUpperCase()} · {node.id}
                                    </text>
                                    <text x={12} y={44} fontSize={13} fontWeight={600} fill="#09090b">
                                        {node.label.slice(0, 20)}
                                    </text>
                                </g>
                            );
                        })}
                    </svg>
                </div>

                <aside
                    style={{
                        width: 320,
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
                    <section style={{display: "flex", flexDirection: "column", gap: 6}}>
                        <div style={{fontWeight: 700, fontSize: 12}}>노드 추가</div>
                        <select
                            value={nodeShape}
                            onChange={e => setNodeShape(e.target.value as DiagramNodeShape)}
                            style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                        >
                            <option value="box">Box</option>
                            <option value="rounded">Rounded</option>
                            <option value="service">Service</option>
                            <option value="cylinder">Database (Cylinder)</option>
                            <option value="diamond">Decision (Diamond)</option>
                            <option value="actor">Actor</option>
                        </select>
                        <input
                            value={nodeLabel}
                            onChange={e => setNodeLabel(e.target.value)}
                            placeholder="컴포넌트 이름 (예: API Gateway)"
                            style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                        />
                        <button
                            type="button"
                            onClick={handleAddNode}
                            style={{display: "inline-flex", alignItems: "center", justifyContent: "center", gap: 5, padding: "7px 10px", borderRadius: 6, border: "none", background: "var(--ds-primary)", color: "var(--ds-primary-fg)", fontWeight: 600, cursor: "pointer"}}
                        >
                            <Plus size={13} /> 노드 추가
                        </button>
                    </section>

                    <section style={{display: "flex", flexDirection: "column", gap: 6, borderTop: "1px solid var(--ds-border)", paddingTop: 12}}>
                        <div style={{fontWeight: 700, fontSize: 12, display: "flex", alignItems: "center", gap: 5}}>
                            <GitBranch size={13} /> 관계 연결
                        </div>
                        <select
                            value={edgeFrom}
                            onChange={e => setEdgeFrom(e.target.value)}
                            style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                        >
                            <option value="">출발 노드...</option>
                            {spec.nodes.map(n => (
                                <option key={n.id} value={n.id}>
                                    {n.label} ({n.id})
                                </option>
                            ))}
                        </select>
                        <select
                            value={edgeTo}
                            onChange={e => setEdgeTo(e.target.value)}
                            style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                        >
                            <option value="">도착 노드...</option>
                            {spec.nodes.map(n => (
                                <option key={n.id} value={n.id}>
                                    {n.label} ({n.id})
                                </option>
                            ))}
                        </select>
                        <div style={{display: "grid", gridTemplateColumns: "1fr 100px", gap: 6}}>
                            <input
                                value={edgeLabel}
                                onChange={e => setEdgeLabel(e.target.value)}
                                placeholder="라벨 (예: HTTPS)"
                                style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                            />
                            <select
                                value={edgeStyle}
                                onChange={e => setEdgeStyle(e.target.value as DiagramEdgeStyle)}
                                style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                            >
                                <option value="solid">solid</option>
                                <option value="dashed">dashed</option>
                                <option value="bidirectional">both</option>
                            </select>
                        </div>
                        <button
                            type="button"
                            onClick={handleConnect}
                            disabled={!edgeFrom || !edgeTo || edgeFrom === edgeTo}
                            style={{padding: "6px 10px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-subtle)", color: "var(--ds-text)", fontWeight: 600, cursor: "pointer"}}
                        >
                            연결하기
                        </button>
                    </section>

                    {selectedNodeId && nodeById.has(selectedNodeId) && (
                        <section style={{borderTop: "1px solid var(--ds-border)", paddingTop: 12, display: "flex", justifyContent: "space-between", alignItems: "center"}}>
                            <span style={{fontSize: 12}}>
                                선택됨: <strong>{nodeById.get(selectedNodeId)?.label}</strong>
                            </span>
                            <button
                                type="button"
                                onClick={() => {
                                    diag.removeNode(selectedNodeId);
                                    setSelectedNodeId(null);
                                    bump();
                                }}
                                style={{display: "inline-flex", alignItems: "center", gap: 4, padding: "4px 8px", borderRadius: 6, border: "1px solid #fecaca", background: "#fef2f2", color: "#dc2626", fontSize: 11.5, cursor: "pointer"}}
                            >
                                <Trash2 size={12} /> 삭제
                            </button>
                        </section>
                    )}

                    <section style={{borderTop: "1px solid var(--ds-border)", paddingTop: 12}}>
                        <div style={{display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 6}}>
                            <span style={{fontWeight: 700, fontSize: 12}}>Mermaid 코드</span>
                            <button
                                type="button"
                                onClick={() => {
                                    void navigator.clipboard?.writeText(mermaid);
                                    setCopiedMermaid(true);
                                    setTimeout(() => setCopiedMermaid(false), 1500);
                                }}
                                style={{display: "inline-flex", alignItems: "center", gap: 4, padding: "3px 7px", borderRadius: 5, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)", fontSize: 11, cursor: "pointer"}}
                            >
                                <Copy size={11} /> {copiedMermaid ? "복사됨" : "복사"}
                            </button>
                        </div>
                        <pre style={{margin: 0, padding: 8, borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", fontSize: 11, fontFamily: "ui-monospace, SFMono-Regular, Menlo, monospace", maxHeight: 200, overflow: "auto"}}>
                            {mermaid}
                        </pre>
                    </section>
                </aside>
            </div>
        </div>
    );
}
