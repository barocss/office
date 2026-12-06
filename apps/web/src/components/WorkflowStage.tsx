import {useEffect, useMemo, useState} from "react";
import {AlertTriangle, CheckCircle2, Copy, GitBranch, Play, Plus, Trash2, Workflow} from "lucide-react";
import type {DocUnit, Workspace} from "@barocss/office-core";
import {createOffice} from "@barocss/office-sdk";
import {NonDocStageActions} from "./NonDocStageActions.tsx";
import type {WorkflowNodeType, WorkflowTriggerMode} from "@barocss/office-sdk";

export interface WorkflowStageProps {
    workspace: Workspace;
    unit: DocUnit;
    onMutated?: () => void;
}

const NODE_COLORS: Record<WorkflowNodeType, {bg: string; border: string; badge: string}> = {
    trigger: {bg: "#eff6ff", border: "#3b82f6", badge: "TRIGGER"},
    action: {bg: "#f4f4f5", border: "#52525b", badge: "ACTION"},
    condition: {bg: "#fffbeb", border: "#d97706", badge: "CONDITION"},
    transform: {bg: "#ecfdf5", border: "#059669", badge: "TRANSFORM"},
    ai_agent: {bg: "#f5f3ff", border: "#7c3aed", badge: "AI AGENT"},
    deploy: {bg: "#fef2f2", border: "#dc2626", badge: "DEPLOY"},
};

export default function WorkflowStage({workspace, unit, onMutated}: WorkflowStageProps) {
    const [rev, setRev] = useState(0);
    const [selectedNodeId, setSelectedNodeId] = useState<string | null>(null);
    const [newNodeType, setNewNodeType] = useState<WorkflowNodeType>("action");
    const [newNodeLabel, setNewNodeLabel] = useState("");
    const [newSecretRef, setNewSecretRef] = useState("");
    const [edgeFrom, setEdgeFrom] = useState("");
    const [edgeTo, setEdgeTo] = useState("");
    const [edgeCondition, setEdgeCondition] = useState("");
    const [copiedYaml, setCopiedYaml] = useState(false);

    useEffect(() => {
        const unsub = unit.client.subscribe({
            update: () => setRev(r => r + 1),
        });
        return unsub;
    }, [unit]);

    const wf = useMemo(() => createOffice(workspace).workflow(unit.id), [workspace, unit.id, rev]);
    const spec = useMemo(() => wf.getSpec(), [wf, rev]);
    const topo = useMemo(() => wf.topologicalOrder(), [wf, rev]);
    const lint = useMemo(() => wf.lint(), [wf, rev]);
    const yaml = useMemo(() => wf.exportPipelineYaml(), [wf, rev]);

    const bump = () => {
        setRev(r => r + 1);
        onMutated?.();
    };

    const handleAddNode = () => {
        const label = newNodeLabel.trim() || `${newNodeType} step`;
        const idx = spec.nodes.length;
        const col = idx % 3;
        const row = Math.floor(idx / 3);
        const added = wf.addNode({
            type: newNodeType,
            label,
            x: 60 + col * 240,
            y: 60 + row * 120,
            ...(newSecretRef.trim() ? {secretRef: newSecretRef.trim()} : {}),
        });
        setSelectedNodeId(added.id);
        setNewNodeLabel("");
        setNewSecretRef("");
        bump();
    };

    const handleConnect = () => {
        if (!edgeFrom || !edgeTo || edgeFrom === edgeTo) return;
        wf.connect({
            fromNodeId: edgeFrom,
            toNodeId: edgeTo,
            ...(edgeCondition.trim() ? {conditionLabel: edgeCondition.trim()} : {}),
        });
        setEdgeCondition("");
        bump();
    };

    const nodeById = useMemo(() => new Map(spec.nodes.map(n => [n.id, n])), [spec.nodes]);

    return (
        <div
            data-testid="workflow-stage"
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
            {/* Header Bar */}
            <div
                style={{
                    display: "flex",
                    alignItems: "center",
                    justifyContent: "space-between",
                    gap: 12,
                    padding: "10px 16px",
                    borderBottom: "1px solid var(--ds-border)",
                    background: "var(--ds-bg-surface)",
                }}
            >
                <div style={{display: "flex", alignItems: "center", gap: 10, minWidth: 0}}>
                    <Workflow size={16} />
                    <strong style={{fontSize: 14}}>{spec.header.title}</strong>
                    <select
                        value={spec.header.triggerMode}
                        onChange={e => {
                            wf.setHeader({triggerMode: e.target.value as WorkflowTriggerMode});
                            bump();
                        }}
                        style={{
                            fontSize: 12,
                            padding: "3px 8px",
                            borderRadius: 6,
                            border: "1px solid var(--ds-border)",
                            background: "var(--ds-bg-canvas)",
                            color: "var(--ds-text)",
                        }}
                    >
                        <option value="manual">Trigger: manual</option>
                        <option value="webhook">Trigger: webhook</option>
                        <option value="schedule">Trigger: schedule</option>
                        <option value="event">Trigger: event</option>
                    </select>
                </div>
                <div style={{display: "flex", alignItems: "center", gap: 8, fontSize: 12}}>
                    <NonDocStageActions
                        workspace={workspace}
                        unitId={unit.id}
                        exportLabel="YAML"
                        exportFilename={`${unit.id}.yml`}
                        exportMime="text/yaml;charset=utf-8"
                        getExportText={() => wf.exportPipelineYaml()}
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
                        {lint.ok ? "DAG Valid" : `Errors: ${lint.errorCount}`}
                    </span>
                    <span style={{color: "var(--ds-text-muted)"}}>
                        {spec.nodes.length} nodes · {spec.edges.length} edges
                    </span>
                </div>
            </div>

            {/* Body: Interactive SVG DAG Canvas + Right Inspector */}
            <div style={{flex: 1, minHeight: 0, display: "flex", overflow: "hidden"}}>
                {/* DAG Canvas */}
                <div style={{flex: 1, minWidth: 0, overflow: "auto", position: "relative", padding: 16}}>
                    <svg
                        width={Math.max(820, ...spec.nodes.map(n => n.x + 240))}
                        height={Math.max(460, ...spec.nodes.map(n => n.y + 140))}
                        style={{
                            background: "var(--ds-bg-surface)",
                            border: "1px solid var(--ds-border)",
                            borderRadius: 10,
                            display: "block",
                        }}
                    >
                        <defs>
                            <marker id="wf-arrow" markerWidth="10" markerHeight="10" refX="8" refY="3" orient="auto">
                                <path d="M0,0 L0,6 L9,3 z" fill="#71717a" />
                            </marker>
                        </defs>

                        {/* Edges */}
                        {spec.edges.map(edge => {
                            const from = nodeById.get(edge.fromNodeId);
                            const to = nodeById.get(edge.toNodeId);
                            if (!from || !to) return null;
                            const x1 = from.x + 190;
                            const y1 = from.y + 36;
                            const x2 = to.x;
                            const y2 = to.y + 36;
                            const midX = (x1 + x2) / 2;
                            return (
                                <g key={edge.id}>
                                    <path
                                        d={`M ${x1} ${y1} C ${midX} ${y1}, ${midX} ${y2}, ${x2} ${y2}`}
                                        fill="none"
                                        stroke="#71717a"
                                        strokeWidth={2}
                                        markerEnd="url(#wf-arrow)"
                                    />
                                    {edge.conditionLabel && (
                                        <text
                                            x={midX}
                                            y={(y1 + y2) / 2 - 6}
                                            textAnchor="middle"
                                            fontSize={11}
                                            fill="#71717a"
                                        >
                                            {edge.conditionLabel}
                                        </text>
                                    )}
                                </g>
                            );
                        })}

                        {/* Nodes */}
                        {spec.nodes.map(node => {
                            const palette = NODE_COLORS[node.type] ?? NODE_COLORS.action;
                            const isSelected = selectedNodeId === node.id;
                            const isCycle = topo.cycleNodeIds.includes(node.id);
                            return (
                                <g
                                    key={node.id}
                                    transform={`translate(${node.x}, ${node.y})`}
                                    onClick={() => setSelectedNodeId(node.id)}
                                    style={{cursor: "pointer"}}
                                >
                                    <rect
                                        width={190}
                                        height={72}
                                        rx={10}
                                        fill={palette.bg}
                                        stroke={isCycle ? "#dc2626" : isSelected ? "#09090b" : palette.border}
                                        strokeWidth={isSelected || isCycle ? 2.5 : 1.5}
                                    />
                                    <text x={12} y={22} fontSize={10} fontWeight={700} fill={palette.border}>
                                        {palette.badge} · {node.id}
                                    </text>
                                    <text x={12} y={44} fontSize={13} fontWeight={600} fill="#09090b">
                                        {node.label.slice(0, 22)}
                                    </text>
                                    {node.secretRef && (
                                        <text x={12} y={60} fontSize={10} fill="#52525b">
                                            secret: {node.secretRef}
                                        </text>
                                    )}
                                </g>
                            );
                        })}
                    </svg>

                    {/* Topological Execution Order Strip */}
                    <div
                        style={{
                            marginTop: 12,
                            padding: "10px 12px",
                            borderRadius: 8,
                            border: "1px solid var(--ds-border)",
                            background: "var(--ds-bg-surface)",
                            display: "flex",
                            alignItems: "center",
                            gap: 8,
                            flexWrap: "wrap",
                            fontSize: 12,
                        }}
                    >
                        <Play size={13} />
                        <strong>Execution Order:</strong>
                        {topo.hasCycle ? (
                            <span style={{color: "#dc2626", fontWeight: 600}}>
                                Cycle detected ({topo.cycleNodeIds.join(" → ")})
                            </span>
                        ) : topo.orderedNodeIds.length === 0 ? (
                            <span style={{color: "var(--ds-text-muted)"}}>노드를 추가해 파이프라인을 구성하세요.</span>
                        ) : (
                            topo.orderedNodeIds.map((id, i) => (
                                <span key={id} style={{display: "inline-flex", alignItems: "center", gap: 6}}>
                                    <code style={{padding: "2px 6px", borderRadius: 4, background: "var(--ds-bg-subtle)"}}>
                                        {nodeById.get(id)?.label ?? id}
                                    </code>
                                    {i < topo.orderedNodeIds.length - 1 && <span>→</span>}
                                </span>
                            ))
                        )}
                    </div>
                </div>

                {/* Right Inspector Panel */}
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
                    {/* Add Node */}
                    <section style={{display: "flex", flexDirection: "column", gap: 6}}>
                        <div style={{fontWeight: 700, fontSize: 12}}>노드 추가</div>
                        <select
                            value={newNodeType}
                            onChange={e => setNewNodeType(e.target.value as WorkflowNodeType)}
                            style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                        >
                            <option value="trigger">Trigger</option>
                            <option value="action">Action</option>
                            <option value="condition">Condition</option>
                            <option value="transform">Transform</option>
                            <option value="ai_agent">AI Agent</option>
                            <option value="deploy">Deploy</option>
                        </select>
                        <input
                            value={newNodeLabel}
                            onChange={e => setNewNodeLabel(e.target.value)}
                            placeholder="노드 이름 (예: Run Unit Tests)"
                            style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                        />
                        <input
                            value={newSecretRef}
                            onChange={e => setNewSecretRef(e.target.value)}
                            placeholder="secretRef (선택, 예: DEPLOY_TOKEN)"
                            style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                        />
                        <button
                            type="button"
                            onClick={handleAddNode}
                            style={{
                                display: "inline-flex",
                                alignItems: "center",
                                justifyContent: "center",
                                gap: 6,
                                padding: "7px 10px",
                                borderRadius: 6,
                                border: "none",
                                background: "var(--ds-primary)",
                                color: "var(--ds-primary-fg)",
                                fontWeight: 600,
                                cursor: "pointer",
                            }}
                        >
                            <Plus size={13} /> 노드 추가
                        </button>
                    </section>

                    {/* Connect Nodes */}
                    <section style={{display: "flex", flexDirection: "column", gap: 6, borderTop: "1px solid var(--ds-border)", paddingTop: 12}}>
                        <div style={{fontWeight: 700, fontSize: 12, display: "flex", alignItems: "center", gap: 5}}>
                            <GitBranch size={13} /> 엣지 연결
                        </div>
                        <select
                            value={edgeFrom}
                            onChange={e => setEdgeFrom(e.target.value)}
                            style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                        >
                            <option value="">출발 노드 선택...</option>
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
                            <option value="">도착 노드 선택...</option>
                            {spec.nodes.map(n => (
                                <option key={n.id} value={n.id}>
                                    {n.label} ({n.id})
                                </option>
                            ))}
                        </select>
                        <input
                            value={edgeCondition}
                            onChange={e => setEdgeCondition(e.target.value)}
                            placeholder="조건 라벨 (선택, 예: on_success)"
                            style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                        />
                        <button
                            type="button"
                            onClick={handleConnect}
                            disabled={!edgeFrom || !edgeTo || edgeFrom === edgeTo}
                            style={{
                                padding: "6px 10px",
                                borderRadius: 6,
                                border: "1px solid var(--ds-border)",
                                background: "var(--ds-bg-subtle)",
                                color: "var(--ds-text)",
                                fontWeight: 600,
                                cursor: "pointer",
                            }}
                        >
                            연결하기
                        </button>
                    </section>

                    {/* Selected Node Quick Delete */}
                    {selectedNodeId && nodeById.has(selectedNodeId) && (
                        <section style={{borderTop: "1px solid var(--ds-border)", paddingTop: 12, display: "flex", justifyContent: "space-between", alignItems: "center"}}>
                            <span style={{fontSize: 12}}>
                                선택됨: <strong>{nodeById.get(selectedNodeId)?.label}</strong>
                            </span>
                            <button
                                type="button"
                                onClick={() => {
                                    wf.removeNode(selectedNodeId);
                                    setSelectedNodeId(null);
                                    bump();
                                }}
                                style={{
                                    display: "inline-flex",
                                    alignItems: "center",
                                    gap: 4,
                                    padding: "4px 8px",
                                    borderRadius: 6,
                                    border: "1px solid #fecaca",
                                    background: "#fef2f2",
                                    color: "#dc2626",
                                    fontSize: 11.5,
                                    cursor: "pointer",
                                }}
                            >
                                <Trash2 size={12} /> 삭제
                            </button>
                        </section>
                    )}

                    {/* Lint Issues */}
                    <section style={{borderTop: "1px solid var(--ds-border)", paddingTop: 12}}>
                        <div style={{fontWeight: 700, fontSize: 12, marginBottom: 6}}>
                            Lint 진단 ({lint.issues.length})
                        </div>
                        {lint.issues.length === 0 ? (
                            <div style={{fontSize: 11.5, color: "#059669"}}>✓ DAG 사이클·시크릿·연결 이슈 없음</div>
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

                    {/* Pipeline YAML Export */}
                    <section style={{borderTop: "1px solid var(--ds-border)", paddingTop: 12}}>
                        <div style={{display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 6}}>
                            <span style={{fontWeight: 700, fontSize: 12}}>Pipeline YAML</span>
                            <button
                                type="button"
                                onClick={() => {
                                    void navigator.clipboard?.writeText(yaml);
                                    setCopiedYaml(true);
                                    setTimeout(() => setCopiedYaml(false), 1500);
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
                                <Copy size={11} /> {copiedYaml ? "복사됨" : "복사"}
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
                                overflowX: "auto",
                                maxHeight: 200,
                            }}
                        >
                            {yaml}
                        </pre>
                    </section>
                </aside>
            </div>
        </div>
    );
}
