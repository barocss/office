import {useState} from "react";
import {Bot, Check, History, Lock, MessageSquare, Play, RotateCcw, Send, Unlock, X} from "lucide-react";
import type {Workspace} from "@barocss/office-core";
import {createOffice} from "@barocss/office-sdk";
import {useLocale} from "../lib/i18n.ts";

interface MultiAgentPopoverProps {
    workspace: Workspace;
    unitId: string;
    onRunSimulation: () => void;
    simRunning: boolean;
    onMutated: () => void;
    onClose: () => void;
}

type CollabTab = "leases" | "comments" | "audit";

export default function MultiAgentPopover({
    workspace,
    unitId,
    onRunSimulation,
    simRunning,
    onMutated,
    onClose,
}: MultiAgentPopoverProps) {
    const {t} = useLocale();
    const [tab, setTab] = useState<CollabTab>("audit");
    const [newCommentTarget, setNewCommentTarget] = useState("section:1");
    const [newCommentBody, setNewCommentBody] = useState("");

    const office = createOffice(workspace);
    const leases = office.collab.listLeases();
    const comments = office.collab.listComments();
    const audit = office.collab.listAudit();

    const handleAddComment = (e: React.FormEvent) => {
        e.preventDefault();
        if (!newCommentBody.trim()) return;
        office.collab.addComment({
            unitId,
            target: newCommentTarget.trim() || "document",
            author: "human-owner",
            body: newCommentBody.trim(),
        });
        setNewCommentBody("");
        onMutated();
    };

    return (
        <div className="ribbon-popover multi-agent-popover no-print" role="dialog" aria-label={t("멀티 에이전트 협업 콘솔", "Multi-Agent Coordination")}>
            <div className="ma-pop-head">
                <div style={{display: "flex", alignItems: "center", gap: 7}}>
                    <Bot size={15} color="#09090b" />
                    <strong>{t("멀티 에이전트 협업", "Multi-Agent Collab")}</strong>
                    <span className="docs-spec-meta">{leases.length} active</span>
                </div>
                <div style={{display: "flex", alignItems: "center", gap: 6}}>
                    <button
                        type="button"
                        className="btn-xs active"
                        disabled={simRunning}
                        onClick={onRunSimulation}
                        style={{display: "inline-flex", alignItems: "center", gap: 4}}
                        title={t("3개 에이전트가 서로 다른 영역을 선점해 동시 편집하는 데모 실행", "Run 3-agent concurrent editing demo")}
                    >
                        <Play size={11} />
                        <span>{simRunning ? t("실행 중...", "Running...") : t("3-에이전트 데모", "3-Agent Demo")}</span>
                    </button>
                    <button type="button" className="tool-btn" style={{padding: 3}} onClick={onClose}>
                        <X size={13} />
                    </button>
                </div>
            </div>

            <div className="ma-pop-tabs" role="tablist">
                <button
                    type="button"
                    role="tab"
                    aria-selected={tab === "leases"}
                    className={`ma-tab-btn ${tab === "leases" ? "active" : ""}`}
                    onClick={() => setTab("leases")}
                >
                    <Lock size={12} />
                    <span>{t("영역 잠금", "Leases")} ({leases.length})</span>
                </button>
                <button
                    type="button"
                    role="tab"
                    aria-selected={tab === "comments"}
                    className={`ma-tab-btn ${tab === "comments" ? "active" : ""}`}
                    onClick={() => setTab("comments")}
                >
                    <MessageSquare size={12} />
                    <span>{t("핸드오프", "Handoffs")} ({comments.filter(c => c.status === "open").length})</span>
                </button>
                <button
                    type="button"
                    role="tab"
                    aria-selected={tab === "audit"}
                    className={`ma-tab-btn ${tab === "audit" ? "active" : ""}`}
                    onClick={() => setTab("audit")}
                >
                    <History size={12} />
                    <span>{t("변경·롤백", "Audit")} ({audit.length})</span>
                </button>
            </div>

            <div className="ma-pop-body">
                {tab === "leases" && (
                    leases.length === 0 ? (
                        <div className="ma-empty">
                            {t("현재 활성 영역 잠금이 없습니다. 상단 '3-에이전트 데모'를 눌러 동시 편집을 확인해 보세요.", "No active region leases. Click '3-Agent Demo' above to watch concurrent agents collaborate.")}
                        </div>
                    ) : (
                        <div className="ma-list">
                            {leases.map(l => (
                                <div key={l.leaseId} className="ma-item">
                                    <div className="ma-item-top">
                                        <span className="ma-actor-dot" style={{background: l.color}} />
                                        <strong>{l.actor}</strong>
                                        <code className="docs-spec-meta">{l.unitId} · {l.scope}</code>
                                        <button
                                            type="button"
                                            className="form-icon-btn"
                                            style={{marginLeft: "auto", width: 22, height: 22}}
                                            title={t("잠금 해제", "Release lease")}
                                            onClick={() => {
                                                office.collab.releaseLease(l.leaseId);
                                                onMutated();
                                            }}
                                        >
                                            <Unlock size={11} />
                                        </button>
                                    </div>
                                    <p className="ma-item-desc">{l.intent}</p>
                                </div>
                            ))}
                        </div>
                    )
                )}

                {tab === "comments" && (
                    <div className="ma-list">
                        <form className="ma-comment-form" onSubmit={handleAddComment}>
                            <div style={{display: "flex", gap: 5}}>
                                <input
                                    className="formula-input"
                                    style={{width: 96, height: 26, fontSize: 11, padding: "0 6px"}}
                                    value={newCommentTarget}
                                    onChange={e => setNewCommentTarget(e.target.value)}
                                    placeholder="section:1"
                                />
                                <input
                                    className="formula-input"
                                    style={{flex: 1, height: 26, fontSize: 11.5, padding: "0 7px"}}
                                    value={newCommentBody}
                                    onChange={e => setNewCommentBody(e.target.value)}
                                    placeholder={t("@finance-agent 수치 검토 요청...", "@finance-agent verify numbers...")}
                                />
                                <button type="submit" className="btn-xs active" style={{height: 26, padding: "0 8px"}}>
                                    <Send size={11} />
                                </button>
                            </div>
                        </form>
                        {comments.length === 0 ? (
                            <div className="ma-empty">{t("아직 핸드오프 코멘트가 없습니다.", "No handoff threads yet.")}</div>
                        ) : (
                            comments.map(c => (
                                <div key={c.id} className={`ma-item ${c.status === "resolved" ? "is-resolved" : ""}`}>
                                    <div className="ma-item-top">
                                        <strong>{c.author}</strong>
                                        <code className="docs-spec-meta">{c.unitId} · {c.target}</code>
                                        {c.status === "open" ? (
                                            <button
                                                type="button"
                                                className="btn-xs"
                                                style={{marginLeft: "auto", height: 20, fontSize: 10.5}}
                                                onClick={() => {
                                                    office.collab.resolveComment(c.id, "human-owner");
                                                    onMutated();
                                                }}
                                            >
                                                <Check size={10} /> {t("완료", "Resolve")}
                                            </button>
                                        ) : (
                                            <span style={{marginLeft: "auto", fontSize: 10.5, color: "#059669", fontWeight: 600}}>
                                                ✓ {c.resolvedBy}
                                            </span>
                                        )}
                                    </div>
                                    <p className="ma-item-desc">{c.body}</p>
                                    {c.replies.length > 0 && (
                                        <div className="ma-replies">
                                            {c.replies.map(r => (
                                                <div key={r.id} className="ma-reply">
                                                    <strong>{r.author}:</strong> {r.body}
                                                </div>
                                            ))}
                                        </div>
                                    )}
                                </div>
                            ))
                        )}
                    </div>
                )}

                {tab === "audit" && (
                    audit.length === 0 ? (
                        <div className="ma-empty">
                            {t("기록된 에이전트 편집 이력이 없습니다. '3-에이전트 데모'를 실행하면 에이전트별 변경과 선택적 롤백을 바로 테스트할 수 있습니다.", "No agent edits recorded yet. Run '3-Agent Demo' to test per-agent attribution and selective rollback.")}
                        </div>
                    ) : (
                        <div className="ma-list">
                            {audit.map(rec => (
                                <div key={rec.id} className={`ma-item ${rec.rolledBack ? "is-resolved" : ""}`}>
                                    <div className="ma-item-top">
                                        <span className="ma-actor-dot" style={{background: rec.color}} />
                                        <strong>{rec.actor}</strong>
                                        <code className="docs-spec-meta">{rec.unitId} · {rec.scope}</code>
                                        {rec.rollbackPayload && !rec.rolledBack && (
                                            <button
                                                type="button"
                                                className="btn-xs"
                                                style={{marginLeft: "auto", height: 21, fontSize: 10.5, display: "inline-flex", alignItems: "center", gap: 3}}
                                                onClick={() => {
                                                    office.collab.rollbackEdit(rec.id);
                                                    office.syncBindings();
                                                    onMutated();
                                                }}
                                                title={t("다른 에이전트 작업은 유지하고 이 변경만 선택적 롤백", "Revert only this agent edit")}
                                            >
                                                <RotateCcw size={10} /> {t("롤백", "Rollback")}
                                            </button>
                                        )}
                                        {rec.rolledBack && (
                                            <span style={{marginLeft: "auto", fontSize: 10.5, color: "#71717a", fontWeight: 600}}>
                                                {t("롤백됨", "Reverted")}
                                            </span>
                                        )}
                                    </div>
                                    <p className="ma-item-desc">{rec.summary}</p>
                                </div>
                            ))}
                        </div>
                    )
                )}
            </div>
        </div>
    );
}
