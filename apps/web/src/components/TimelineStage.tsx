import {useEffect, useMemo, useState} from "react";
import {AlertTriangle, CheckCircle2, Copy, Film, Flag, Plus, Trash2} from "lucide-react";
import type {DocUnit, Workspace} from "@barocss/office-core";
import {createOffice} from "@barocss/office-sdk";
import {NonDocStageActions} from "./NonDocStageActions.tsx";
import type {TimelineTrackKind} from "@barocss/office-sdk";

export interface TimelineStageProps {
    workspace: Workspace;
    unit: DocUnit;
    onMutated?: () => void;
}

const TRACK_COLORS: Record<TimelineTrackKind, string> = {
    video: "#2563eb",
    audio: "#059669",
    subtitle: "#d97706",
    overlay: "#7c3aed",
};

function formatTimecode(ms: number): string {
    const s = Math.max(0, Math.floor(ms / 1000));
    const m = Math.floor(s / 60);
    const rem = s % 60;
    return `${String(m).padStart(2, "0")}:${String(rem).padStart(2, "0")}`;
}

export default function TimelineStage({workspace, unit, onMutated}: TimelineStageProps) {
    const [rev, setRev] = useState(0);
    const [playheadMs, setPlayheadMs] = useState(0);
    const [trackId, setTrackId] = useState("");
    const [clipLabel, setClipLabel] = useState("");
    const [clipStartSec, setClipStartSec] = useState("0");
    const [clipDurSec, setClipDurSec] = useState("4");
    const [clipText, setClipText] = useState("");
    const [markerLabel, setMarkerLabel] = useState("");
    const [copiedSrt, setCopiedSrt] = useState(false);

    useEffect(() => {
        const unsub = unit.client.subscribe({
            update: () => setRev(r => r + 1),
        });
        return unsub;
    }, [unit]);

    const tl = useMemo(() => createOffice(workspace).timeline(unit.id), [workspace, unit.id, rev]);
    const spec = useMemo(() => tl.getSpec(), [tl, rev]);
    const lint = useMemo(() => tl.lint(), [tl, rev]);
    const srt = useMemo(() => tl.exportSrt(), [tl, rev]);

    const activeTrackId = trackId || spec.tracks[0]?.id || "track-video-1";
    const timelineSpanMs = Math.max(20_000, spec.totalDurationMs + 5000);
    const pxPerSec = 42;
    const canvasWidth = Math.max(760, Math.ceil((timelineSpanMs / 1000) * pxPerSec));

    const bump = () => {
        setRev(r => r + 1);
        onMutated?.();
    };

    const handleAddClip = () => {
        if (!spec.tracks.some(t => t.id === activeTrackId)) {
            tl.addTrack({id: activeTrackId, kind: "video", name: "Video 1"});
        }
        const track = spec.tracks.find(t => t.id === activeTrackId);
        const startMs = Math.max(0, Math.round((Number(clipStartSec) || 0) * 1000));
        const durationMs = Math.max(500, Math.round((Number(clipDurSec) || 3) * 1000));
        tl.addClip({
            trackId: activeTrackId,
            label: clipLabel.trim() || "New Clip",
            startMs,
            durationMs,
            ...(clipText.trim() ? {text: clipText.trim()} : {}),
            color: TRACK_COLORS[track?.kind ?? "video"],
        });
        setClipLabel("");
        setClipText("");
        setClipStartSec(String((startMs + durationMs) / 1000));
        bump();
    };

    const handleAddMarker = () => {
        if (!markerLabel.trim()) return;
        tl.addMarker({timeMs: playheadMs, label: markerLabel.trim()});
        setMarkerLabel("");
        bump();
    };

    return (
        <div
            data-testid="timeline-stage"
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
                    <Film size={16} />
                    <strong style={{fontSize: 14}}>{spec.header.title}</strong>
                    <code style={{fontSize: 11.5, padding: "2px 6px", borderRadius: 4, background: "var(--ds-bg-subtle)"}}>
                        {spec.header.resolution} · {spec.header.fps}fps
                    </code>
                    <span style={{fontSize: 12, color: "var(--ds-text-muted)"}}>
                        Playhead: <strong>{formatTimecode(playheadMs)}</strong> / {formatTimecode(spec.totalDurationMs)}
                    </span>
                </div>
                <div style={{display: "flex", alignItems: "center", gap: 8, fontSize: 12}}>
                    <NonDocStageActions
                        workspace={workspace}
                        unitId={unit.id}
                        exportLabel="SRT"
                        exportFilename={`${unit.id}.srt`}
                        exportMime="text/plain;charset=utf-8"
                        getExportText={() => tl.exportSrt()}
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
                        {lint.ok ? "Timeline Valid" : `Errors: ${lint.errorCount}`}
                    </span>
                    <span style={{color: "var(--ds-text-muted)"}}>
                        {spec.tracks.length} tracks · {spec.clips.length} clips
                    </span>
                </div>
            </div>

            {/* Body */}
            <div style={{flex: 1, minHeight: 0, display: "flex", overflow: "hidden"}}>
                {/* Multi-Track Timeline Canvas */}
                <div style={{flex: 1, minWidth: 0, overflow: "auto", padding: 16}}>
                    {/* Scrubber */}
                    <div style={{display: "flex", alignItems: "center", gap: 10, marginBottom: 12}}>
                        <span style={{fontSize: 12, fontWeight: 600}}>Scrub:</span>
                        <input
                            type="range"
                            min={0}
                            max={timelineSpanMs}
                            step={250}
                            value={playheadMs}
                            onChange={e => setPlayheadMs(Number(e.target.value))}
                            style={{flex: 1}}
                        />
                        <code style={{fontSize: 12}}>{formatTimecode(playheadMs)}</code>
                    </div>

                    <div
                        style={{
                            border: "1px solid var(--ds-border)",
                            borderRadius: 10,
                            background: "var(--ds-bg-surface)",
                            overflowX: "auto",
                        }}
                    >
                        <div style={{minWidth: canvasWidth + 140, position: "relative"}}>
                            {/* Time Ruler */}
                            <div
                                style={{
                                    display: "flex",
                                    borderBottom: "1px solid var(--ds-border)",
                                    height: 28,
                                    background: "var(--ds-bg-subtle)",
                                    fontSize: 10.5,
                                    color: "var(--ds-text-muted)",
                                }}
                            >
                                <div style={{width: 140, flexShrink: 0, padding: "6px 10px", fontWeight: 600}}>Tracks</div>
                                <div style={{position: "relative", flex: 1}}>
                                    {Array.from({length: Math.ceil(timelineSpanMs / 2000) + 1}, (_, i) => (
                                        <span
                                            key={i}
                                            style={{
                                                position: "absolute",
                                                left: i * 2 * pxPerSec,
                                                top: 6,
                                                borderLeft: "1px solid var(--ds-border)",
                                                paddingLeft: 4,
                                            }}
                                        >
                                            {formatTimecode(i * 2000)}
                                        </span>
                                    ))}
                                    {spec.markers.map(m => (
                                        <span
                                            key={m.id}
                                            title={`${m.label} (${formatTimecode(m.timeMs)})`}
                                            style={{
                                                position: "absolute",
                                                left: (m.timeMs / 1000) * pxPerSec,
                                                top: 2,
                                                padding: "1px 5px",
                                                borderRadius: 4,
                                                background: m.color,
                                                color: "#fff",
                                                fontSize: 10,
                                                fontWeight: 700,
                                            }}
                                        >
                                            {m.label}
                                        </span>
                                    ))}
                                </div>
                            </div>

                            {/* Playhead vertical line */}
                            <div
                                style={{
                                    position: "absolute",
                                    top: 28,
                                    bottom: 0,
                                    left: 140 + (playheadMs / 1000) * pxPerSec,
                                    width: 2,
                                    background: "#dc2626",
                                    zIndex: 5,
                                    pointerEvents: "none",
                                }}
                            />

                            {/* Track Rows */}
                            {spec.tracks.map(track => {
                                const trackClips = spec.clips.filter(c => c.trackId === track.id);
                                return (
                                    <div
                                        key={track.id}
                                        style={{
                                            display: "flex",
                                            borderBottom: "1px solid var(--ds-border)",
                                            minHeight: 54,
                                        }}
                                    >
                                        <div
                                            style={{
                                                width: 140,
                                                flexShrink: 0,
                                                padding: "8px 10px",
                                                borderRight: "1px solid var(--ds-border)",
                                                fontSize: 12,
                                            }}
                                        >
                                            <div style={{fontWeight: 600}}>{track.name}</div>
                                            <div style={{fontSize: 10.5, color: "var(--ds-text-muted)"}}>{track.kind}</div>
                                        </div>
                                        <div style={{position: "relative", flex: 1, height: 54}}>
                                            {trackClips.map(clip => (
                                                <div
                                                    key={clip.id}
                                                    style={{
                                                        position: "absolute",
                                                        left: (clip.startMs / 1000) * pxPerSec,
                                                        top: 7,
                                                        width: Math.max(36, (clip.durationMs / 1000) * pxPerSec),
                                                        height: 40,
                                                        borderRadius: 6,
                                                        background: clip.color,
                                                        color: "#ffffff",
                                                        padding: "4px 8px",
                                                        fontSize: 11,
                                                        display: "flex",
                                                        alignItems: "center",
                                                        justifyContent: "space-between",
                                                        gap: 4,
                                                        overflow: "hidden",
                                                        boxSizing: "border-box",
                                                    }}
                                                >
                                                    <span style={{fontWeight: 600, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis"}}>
                                                        {clip.text || clip.label}
                                                    </span>
                                                    <button
                                                        type="button"
                                                        onClick={() => {
                                                            tl.removeClip(clip.id);
                                                            bump();
                                                        }}
                                                        style={{
                                                            border: "none",
                                                            background: "rgba(0,0,0,0.22)",
                                                            color: "#fff",
                                                            borderRadius: 4,
                                                            padding: 2,
                                                            cursor: "pointer",
                                                            display: "inline-flex",
                                                        }}
                                                        title="클립 삭제"
                                                    >
                                                        <Trash2 size={11} />
                                                    </button>
                                                </div>
                                            ))}
                                        </div>
                                    </div>
                                );
                            })}
                        </div>
                    </div>
                </div>

                {/* Right Inspector */}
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
                    <section style={{display: "flex", flexDirection: "column", gap: 6}}>
                        <div style={{fontWeight: 700, fontSize: 12}}>클립 추가</div>
                        <select
                            value={activeTrackId}
                            onChange={e => setTrackId(e.target.value)}
                            style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                        >
                            {spec.tracks.map(t => (
                                <option key={t.id} value={t.id}>
                                    {t.name} ({t.kind})
                                </option>
                            ))}
                        </select>
                        <input
                            value={clipLabel}
                            onChange={e => setClipLabel(e.target.value)}
                            placeholder="클립 이름 (예: Intro Cut)"
                            style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                        />
                        <div style={{display: "grid", gridTemplateColumns: "1fr 1fr", gap: 6}}>
                            <input
                                type="number"
                                min={0}
                                step={0.5}
                                value={clipStartSec}
                                onChange={e => setClipStartSec(e.target.value)}
                                placeholder="시작(초)"
                                style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                            />
                            <input
                                type="number"
                                min={0.5}
                                step={0.5}
                                value={clipDurSec}
                                onChange={e => setClipDurSec(e.target.value)}
                                placeholder="길이(초)"
                                style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                            />
                        </div>
                        <input
                            value={clipText}
                            onChange={e => setClipText(e.target.value)}
                            placeholder="자막 텍스트 (선택 · SRT 내보내기 반영)"
                            style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                        />
                        <button
                            type="button"
                            onClick={handleAddClip}
                            style={{
                                display: "inline-flex",
                                alignItems: "center",
                                justifyContent: "center",
                                gap: 5,
                                padding: "7px 10px",
                                borderRadius: 6,
                                border: "none",
                                background: "var(--ds-primary)",
                                color: "var(--ds-primary-fg)",
                                fontWeight: 600,
                                cursor: "pointer",
                            }}
                        >
                            <Plus size={13} /> 클립 추가
                        </button>
                    </section>

                    <section style={{display: "flex", flexDirection: "column", gap: 6, borderTop: "1px solid var(--ds-border)", paddingTop: 12}}>
                        <div style={{fontWeight: 700, fontSize: 12, display: "flex", alignItems: "center", gap: 5}}>
                            <Flag size={12} /> 플레이헤드 마커 ({formatTimecode(playheadMs)})
                        </div>
                        <div style={{display: "flex", gap: 6}}>
                            <input
                                value={markerLabel}
                                onChange={e => setMarkerLabel(e.target.value)}
                                placeholder="마커 라벨"
                                style={{flex: 1, padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                            />
                            <button
                                type="button"
                                onClick={handleAddMarker}
                                style={{padding: "6px 10px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-subtle)", color: "var(--ds-text)", fontWeight: 600, cursor: "pointer"}}
                            >
                                추가
                            </button>
                        </div>
                    </section>

                    <section style={{borderTop: "1px solid var(--ds-border)", paddingTop: 12}}>
                        <div style={{display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 6}}>
                            <span style={{fontWeight: 700, fontSize: 12}}>SRT 자막 내보내기</span>
                            <button
                                type="button"
                                onClick={() => {
                                    void navigator.clipboard?.writeText(srt);
                                    setCopiedSrt(true);
                                    setTimeout(() => setCopiedSrt(false), 1500);
                                }}
                                style={{display: "inline-flex", alignItems: "center", gap: 4, padding: "3px 7px", borderRadius: 5, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)", fontSize: 11, cursor: "pointer"}}
                            >
                                <Copy size={11} /> {copiedSrt ? "복사됨" : "복사"}
                            </button>
                        </div>
                        <pre style={{margin: 0, padding: 8, borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", fontSize: 11, fontFamily: "ui-monospace, SFMono-Regular, Menlo, monospace", maxHeight: 160, overflow: "auto"}}>
                            {srt || "(자막 클립이 없습니다)"}
                        </pre>
                    </section>
                </aside>
            </div>
        </div>
    );
}
