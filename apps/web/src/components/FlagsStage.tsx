import {useEffect, useMemo, useState} from "react";
import {AlertTriangle, CheckCircle2, Flag, FlaskConical, Plus} from "lucide-react";
import type {DocUnit, Workspace} from "@barocss/office-core";
import {createOffice} from "@barocss/office-sdk";
import {NonDocStageActions} from "./NonDocStageActions.tsx";

export interface FlagsStageProps {
    workspace: Workspace;
    unit: DocUnit;
    onMutated?: () => void;
}

export default function FlagsStage({workspace, unit, onMutated}: FlagsStageProps) {
    const [rev, setRev] = useState(0);
    const [newKey, setNewKey] = useState("");
    const [newDesc, setNewDesc] = useState("");
    const [newOwner, setNewOwner] = useState("");
    const [evalKey, setEvalKey] = useState("");
    const [evalEnv, setEvalEnv] = useState("prod");
    const [evalUserId, setEvalUserId] = useState("user-42");

    useEffect(() => {
        const unsub = unit.client.subscribe({
            update: () => setRev(r => r + 1),
        });
        return unsub;
    }, [unit]);

    const facade = useMemo(() => createOffice(workspace).flags(unit.id), [workspace, unit.id, rev]);
    const spec = useMemo(() => facade.getSpec(), [facade, rev]);
    const lint = useMemo(() => facade.lint(), [facade, rev]);

    const activeEvalKey = evalKey || spec.flags[0]?.key || "";
    const evalResult = useMemo(
        () => (activeEvalKey ? facade.evaluate(activeEvalKey, {env: evalEnv, userId: evalUserId}) : null),
        [facade, activeEvalKey, evalEnv, evalUserId, rev],
    );

    const bump = () => {
        setRev(r => r + 1);
        onMutated?.();
    };

    const handleAddFlag = () => {
        const key = newKey.trim();
        if (!key) return;
        facade.upsertFlag({
            key,
            description: newDesc.trim(),
            owner: newOwner.trim(),
            enabled: true,
            rolloutPct: 25,
        });
        setEvalKey(key);
        setNewKey("");
        setNewDesc("");
        setNewOwner("");
        bump();
    };

    return (
        <div
            data-testid="flags-stage"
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
                <div style={{display: "flex", alignItems: "center", gap: 8}}>
                    <Flag size={16} />
                    <strong style={{fontSize: 14}}>{spec.title}</strong>
                    <span style={{fontSize: 11.5, color: "var(--ds-text-muted)"}}>
                        Envs: {spec.environments.join(" · ")}
                    </span>
                </div>
                <div style={{display: "flex", alignItems: "center", gap: 8, fontSize: 12}}>
                    <NonDocStageActions
                        workspace={workspace}
                        unitId={unit.id}
                        exportLabel="JSON"
                        exportFilename={`${unit.id}.json`}
                        exportMime="application/json;charset=utf-8"
                        getExportText={() => JSON.stringify(facade.getSpec(), null, 2)}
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
                        {lint.ok ? "Flags Valid" : `Errors: ${lint.errorCount}`}
                    </span>
                    <span style={{color: "var(--ds-text-muted)"}}>{spec.flags.length} flags</span>
                </div>
            </div>

            {/* Body */}
            <div style={{flex: 1, minHeight: 0, display: "flex", overflow: "hidden"}}>
                {/* Flag Table */}
                <div style={{flex: 1, minWidth: 0, overflow: "auto", padding: 16}}>
                    <div
                        style={{
                            display: "grid",
                            gridTemplateColumns: "1.4fr 1.6fr 0.9fr auto",
                            gap: 8,
                            marginBottom: 14,
                            padding: 12,
                            borderRadius: 8,
                            border: "1px solid var(--ds-border)",
                            background: "var(--ds-bg-surface)",
                        }}
                    >
                        <input
                            value={newKey}
                            onChange={e => setNewKey(e.target.value)}
                            placeholder="flag.key (예: ai.search.v2)"
                            style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)", fontSize: 12.5}}
                        />
                        <input
                            value={newDesc}
                            onChange={e => setNewDesc(e.target.value)}
                            placeholder="설명"
                            style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)", fontSize: 12.5}}
                        />
                        <input
                            value={newOwner}
                            onChange={e => setNewOwner(e.target.value)}
                            placeholder="Owner (예: @platform)"
                            style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)", fontSize: 12.5}}
                        />
                        <button
                            type="button"
                            onClick={handleAddFlag}
                            disabled={!newKey.trim()}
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
                            <Plus size={13} /> 플래그 추가
                        </button>
                    </div>

                    <div style={{display: "flex", flexDirection: "column", gap: 8}}>
                        {spec.flags.length === 0 ? (
                            <div style={{padding: 24, textAlign: "center", color: "var(--ds-text-muted)", fontSize: 13}}>
                                아직 등록된 Feature Flag가 없습니다. 위에서 새 플래그를 추가하세요.
                            </div>
                        ) : (
                            spec.flags.map(flag => (
                                <div
                                    key={flag.id}
                                    style={{
                                        padding: 12,
                                        borderRadius: 8,
                                        border: "1px solid var(--ds-border)",
                                        background: "var(--ds-bg-surface)",
                                        display: "flex",
                                        flexDirection: "column",
                                        gap: 8,
                                    }}
                                >
                                    <div style={{display: "flex", alignItems: "center", justifyContent: "space-between", gap: 10}}>
                                        <div>
                                            <code style={{fontWeight: 700, fontSize: 13}}>{flag.key}</code>
                                            {flag.owner && (
                                                <span style={{marginLeft: 8, fontSize: 11.5, color: "var(--ds-text-muted)"}}>
                                                    owner: {flag.owner}
                                                </span>
                                            )}
                                            {flag.description && (
                                                <div style={{fontSize: 12, color: "var(--ds-text-muted)", marginTop: 2}}>
                                                    {flag.description}
                                                </div>
                                            )}
                                        </div>
                                        <div style={{display: "flex", alignItems: "center", gap: 12}}>
                                            <label style={{display: "inline-flex", alignItems: "center", gap: 6, fontSize: 12}}>
                                                <span>Rollout {flag.rolloutPct}%</span>
                                                <input
                                                    type="range"
                                                    min={0}
                                                    max={100}
                                                    step={5}
                                                    value={flag.rolloutPct}
                                                    onChange={e => {
                                                        facade.upsertFlag({key: flag.key, rolloutPct: Number(e.target.value)});
                                                        bump();
                                                    }}
                                                />
                                            </label>
                                            <button
                                                type="button"
                                                onClick={() => {
                                                    facade.upsertFlag({key: flag.key, enabled: !flag.enabled});
                                                    bump();
                                                }}
                                                style={{
                                                    padding: "4px 10px",
                                                    borderRadius: 999,
                                                    border: "1px solid var(--ds-border)",
                                                    background: flag.enabled ? "#059669" : "var(--ds-bg-subtle)",
                                                    color: flag.enabled ? "#ffffff" : "var(--ds-text-muted)",
                                                    fontSize: 11.5,
                                                    fontWeight: 600,
                                                    cursor: "pointer",
                                                }}
                                            >
                                                {flag.enabled ? "ON" : "OFF"}
                                            </button>
                                        </div>
                                    </div>

                                    {/* Per-Environment Override Pills */}
                                    <div style={{display: "flex", alignItems: "center", gap: 6, fontSize: 11.5}}>
                                        <span style={{color: "var(--ds-text-muted)"}}>Env Overrides:</span>
                                        {spec.environments.map(env => {
                                            const ov = flag.envOverrides[env];
                                            const effectiveOn = ov?.enabled ?? flag.enabled;
                                            return (
                                                <button
                                                    key={env}
                                                    type="button"
                                                    onClick={() => {
                                                        facade.upsertFlag({
                                                            key: flag.key,
                                                            envOverrides: {
                                                                ...flag.envOverrides,
                                                                [env]: {enabled: !effectiveOn, rolloutPct: ov?.rolloutPct ?? flag.rolloutPct},
                                                            },
                                                        });
                                                        bump();
                                                    }}
                                                    style={{
                                                        padding: "2px 8px",
                                                        borderRadius: 5,
                                                        border: "1px solid var(--ds-border)",
                                                        background: effectiveOn ? "#ecfdf5" : "var(--ds-bg-canvas)",
                                                        color: effectiveOn ? "#059669" : "var(--ds-text-muted)",
                                                        fontWeight: 600,
                                                        cursor: "pointer",
                                                    }}
                                                >
                                                    {env}: {effectiveOn ? "ON" : "OFF"}
                                                </button>
                                            );
                                        })}
                                    </div>
                                </div>
                            ))
                        )}
                    </div>
                </div>

                {/* Right Panel: Deterministic Evaluator + Lint */}
                <aside
                    style={{
                        width: 310,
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
                    <section style={{display: "flex", flexDirection: "column", gap: 7}}>
                        <div style={{fontWeight: 700, fontSize: 12, display: "flex", alignItems: "center", gap: 5}}>
                            <FlaskConical size={13} /> 실시간 플래그 평가 시뮬레이터
                        </div>
                        <select
                            value={activeEvalKey}
                            onChange={e => setEvalKey(e.target.value)}
                            style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                        >
                            {spec.flags.map(f => (
                                <option key={f.id} value={f.key}>
                                    {f.key}
                                </option>
                            ))}
                        </select>
                        <select
                            value={evalEnv}
                            onChange={e => setEvalEnv(e.target.value)}
                            style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                        >
                            {spec.environments.map(env => (
                                <option key={env} value={env}>
                                    env: {env}
                                </option>
                            ))}
                        </select>
                        <input
                            value={evalUserId}
                            onChange={e => setEvalUserId(e.target.value)}
                            placeholder="userId (예: user-42)"
                            style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                        />
                        {evalResult && (
                            <div
                                style={{
                                    padding: 10,
                                    borderRadius: 8,
                                    border: "1px solid var(--ds-border)",
                                    background: evalResult.enabled ? "#ecfdf5" : "#fafafa",
                                    color: "#18181b",
                                    fontSize: 12,
                                }}
                            >
                                <div>
                                    결과:{" "}
                                    <strong style={{color: evalResult.enabled ? "#059669" : "#71717a"}}>
                                        {evalResult.enabled ? "ENABLED" : "DISABLED"}
                                    </strong>
                                </div>
                                <div style={{fontSize: 11, color: "#52525b", marginTop: 3}}>
                                    reason: <code>{evalResult.reason}</code>
                                    {evalResult.bucket !== undefined ? ` · bucket: ${evalResult.bucket}/99` : ""}
                                </div>
                            </div>
                        )}
                    </section>

                    <section style={{borderTop: "1px solid var(--ds-border)", paddingTop: 12}}>
                        <div style={{fontWeight: 700, fontSize: 12, marginBottom: 6}}>
                            Lint 진단 ({lint.issues.length})
                        </div>
                        {lint.issues.length === 0 ? (
                            <div style={{fontSize: 11.5, color: "#059669"}}>✓ 키 형식·중복·Prod 소유자 이슈 없음</div>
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
                </aside>
            </div>
        </div>
    );
}
