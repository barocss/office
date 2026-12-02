import {useState} from "react";
import {Bot, Check, History, Lock, MessageSquare, Play, RotateCcw, Send, Unlock, X} from "lucide-react";
import type {Workspace} from "@barocss/office-core";
import {createOffice} from "@barocss/office-sdk";
import {useLocale} from "../lib/i18n.ts";
import {Badge, Button, IconButton, Input, SegmentedControl} from "../ui/index.tsx";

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
        <div
            className="ribbon-popover multi-agent-popover no-print"
            role="dialog"
            aria-label={t("멀티 에이전트 협업 콘솔", "Multi-Agent Coordination")}
            style={{
                background: "var(--ds-bg-elevated)",
                border: "1px solid var(--ds-border)",
                borderRadius: "var(--ds-radius-md)",
                boxShadow: "var(--ds-shadow-modal)",
                color: "var(--ds-text)",
            }}
        >
            <div
                className="ma-pop-head"
                style={{
                    background: "var(--ds-bg-surface)",
                    borderBottom: "1px solid var(--ds-border)",
                    color: "var(--ds-text)",
                }}
            >
                <div style={{display: "flex", alignItems: "center", gap: 7, minWidth: 0}}>
                    <Bot size={15} style={{color: "var(--ds-text)", flexShrink: 0}} />
                    <strong style={{fontSize: 13, fontWeight: 600, color: "var(--ds-text)"}}>
                        {t("멀티 에이전트 협업", "Multi-Agent Collab")}
                    </strong>
                    <Badge mono dot={leases.length > 0} tone={leases.length > 0 ? "success" : "neutral"}>
                        {leases.length} active
                    </Badge>
                </div>
                <div style={{display: "flex", alignItems: "center", gap: 6, flexShrink: 0}}>
                    <Button
                        variant="primary"
                        size="xs"
                        disabled={simRunning}
                        onClick={onRunSimulation}
                        icon={<Play size={11} />}
                        title={t("3개 에이전트가 서로 다른 영역을 선점해 동시 편집하는 데모 실행", "Run 3-agent concurrent editing demo")}
                    >
                        {simRunning ? t("실행 중...", "Running...") : t("3-에이전트 데모", "3-Agent Demo")}
                    </Button>
                    <IconButton size="xs" onClick={onClose} aria-label={t("닫기", "Close")}>
                        <X size={13} />
                    </IconButton>
                </div>
            </div>

            <div
                style={{
                    padding: "8px 10px",
                    borderBottom: "1px solid var(--ds-border)",
                    background: "var(--ds-bg-canvas)",
                }}
            >
                <SegmentedControl
                    fullWidth
                    value={tab}
                    onChange={setTab}
                    ariaLabel={t("멀티 에이전트 탭", "Multi-agent tabs")}
                    options={[
                        {
                            value: "leases",
                            label: t("영역 잠금", "Leases"),
                            icon: <Lock size={12} />,
                            badge: leases.length,
                        },
                        {
                            value: "comments",
                            label: t("핸드오프", "Handoffs"),
                            icon: <MessageSquare size={12} />,
                            badge: comments.filter(c => c.status === "open").length,
                        },
                        {
                            value: "audit",
                            label: t("변경·롤백", "Audit"),
                            icon: <History size={12} />,
                            badge: audit.length,
                        },
                    ]}
                />
            </div>

            <div className="ma-pop-body" style={{background: "var(--ds-bg-surface)", color: "var(--ds-text)"}}>
                {tab === "leases" && (
                    leases.length === 0 ? (
                        <div className="ma-empty" style={{color: "var(--ds-text-muted)"}}>
                            {t("현재 활성 영역 잠금이 없습니다. 상단 '3-에이전트 데모'를 눌러 동시 편집을 확인해 보세요.", "No active region leases. Click '3-Agent Demo' above to watch concurrent agents collaborate.")}
                        </div>
                    ) : (
                        <div className="ma-list">
                            {leases.map(l => (
                                <div
                                    key={l.leaseId}
                                    className="ma-item"
                                    style={{
                                        background: "var(--ds-bg-canvas)",
                                        border: "1px solid var(--ds-border)",
                                        borderRadius: "var(--ds-radius-sm)",
                                    }}
                                >
                                    <div className="ma-item-top" style={{color: "var(--ds-text)"}}>
                                        <span className="ma-actor-dot" style={{background: l.color}} />
                                        <strong style={{color: "var(--ds-text)"}}>{l.actor}</strong>
                                        <Badge mono>{l.unitId} · {l.scope}</Badge>
                                        <IconButton
                                            size="xs"
                                            bordered
                                            style={{marginLeft: "auto"}}
                                            title={t("잠금 해제", "Release lease")}
                                            onClick={() => {
                                                office.collab.releaseLease(l.leaseId);
                                                onMutated();
                                            }}
                                        >
                                            <Unlock size={11} />
                                        </IconButton>
                                    </div>
                                    <p className="ma-item-desc" style={{color: "var(--ds-text-secondary)", margin: 0}}>
                                        {l.intent}
                                    </p>
                                </div>
                            ))}
                        </div>
                    )
                )}

                {tab === "comments" && (
                    <div className="ma-list">
                        <form className="ma-comment-form" onSubmit={handleAddComment}>
                            <div style={{display: "flex", gap: 6, alignItems: "center"}}>
                                <Input
                                    style={{width: 96, height: 28, fontSize: 11.5, padding: "0 7px"}}
                                    value={newCommentTarget}
                                    onChange={e => setNewCommentTarget(e.target.value)}
                                    placeholder="section:1"
                                />
                                <Input
                                    style={{flex: 1, height: 28, fontSize: 11.5, padding: "0 8px"}}
                                    value={newCommentBody}
                                    onChange={e => setNewCommentBody(e.target.value)}
                                    placeholder={t("@finance-agent 수치 검토 요청...", "@finance-agent verify numbers...")}
                                />
                                <Button
                                    type="submit"
                                    variant="primary"
                                    size="sm"
                                    icon={<Send size={11} />}
                                    aria-label={t("전송", "Send")}
                                />
                            </div>
                        </form>
                        {comments.length === 0 ? (
                            <div className="ma-empty" style={{color: "var(--ds-text-muted)"}}>
                                {t("아직 핸드오프 코멘트가 없습니다.", "No handoff threads yet.")}
                            </div>
                        ) : (
                            comments.map(c => (
                                <div
                                    key={c.id}
                                    className={`ma-item ${c.status === "resolved" ? "is-resolved" : ""}`}
                                    style={{
                                        background: c.status === "resolved" ? "var(--ds-bg-subtle)" : "var(--ds-bg-canvas)",
                                        border: "1px solid var(--ds-border)",
                                        borderRadius: "var(--ds-radius-sm)",
                                    }}
                                >
                                    <div className="ma-item-top" style={{color: "var(--ds-text)"}}>
                                        <strong style={{color: "var(--ds-text)"}}>{c.author}</strong>
                                        <Badge mono>{c.unitId} · {c.target}</Badge>
                                        {c.status === "open" ? (
                                            <Button
                                                variant="secondary"
                                                size="xs"
                                                style={{marginLeft: "auto"}}
                                                icon={<Check size={10} />}
                                                onClick={() => {
                                                    office.collab.resolveComment(c.id, "human-owner");
                                                    onMutated();
                                                }}
                                            >
                                                {t("완료", "Resolve")}
                                            </Button>
                                        ) : (
                                            <Badge tone="success" style={{marginLeft: "auto"}}>
                                                ✓ {c.resolvedBy}
                                            </Badge>
                                        )}
                                    </div>
                                    <p className="ma-item-desc" style={{color: "var(--ds-text-secondary)", margin: 0}}>
                                        {c.body}
                                    </p>
                                    {c.replies.length > 0 && (
                                        <div
                                            className="ma-replies"
                                            style={{
                                                borderTop: "1px solid var(--ds-border-subtle)",
                                                paddingTop: 5,
                                                marginTop: 2,
                                                display: "flex",
                                                flexDirection: "column",
                                                gap: 3,
                                            }}
                                        >
                                            {c.replies.map(r => (
                                                <div key={r.id} className="ma-reply" style={{color: "var(--ds-text-secondary)"}}>
                                                    <strong style={{color: "var(--ds-text)"}}>{r.author}:</strong> {r.body}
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
                        <div className="ma-empty" style={{color: "var(--ds-text-muted)"}}>
                            {t("기록된 에이전트 편집 이력이 없습니다. '3-에이전트 데모'를 실행하면 에이전트별 변경과 선택적 롤백을 바로 테스트할 수 있습니다.", "No agent edits recorded yet. Run '3-Agent Demo' to test per-agent attribution and selective rollback.")}
                        </div>
                    ) : (
                        <div className="ma-list">
                            {audit.map(rec => (
                                <div
                                    key={rec.id}
                                    className={`ma-item ${rec.rolledBack ? "is-resolved" : ""}`}
                                    style={{
                                        background: rec.rolledBack ? "var(--ds-bg-subtle)" : "var(--ds-bg-canvas)",
                                        border: "1px solid var(--ds-border)",
                                        borderRadius: "var(--ds-radius-sm)",
                                    }}
                                >
                                    <div className="ma-item-top" style={{color: "var(--ds-text)"}}>
                                        <span className="ma-actor-dot" style={{background: rec.color}} />
                                        <strong style={{color: "var(--ds-text)"}}>{rec.actor}</strong>
                                        <Badge mono>{rec.unitId} · {rec.scope}</Badge>
                                        {rec.rollbackPayload && !rec.rolledBack && (
                                            <Button
                                                variant="secondary"
                                                size="xs"
                                                style={{marginLeft: "auto"}}
                                                icon={<RotateCcw size={10} />}
                                                onClick={() => {
                                                    office.collab.rollbackEdit(rec.id);
                                                    office.syncBindings();
                                                    onMutated();
                                                }}
                                                title={t("다른 에이전트 작업은 유지하고 이 변경만 선택적 롤백", "Revert only this agent edit")}
                                            >
                                                {t("롤백", "Rollback")}
                                            </Button>
                                        )}
                                        {rec.rolledBack && (
                                            <Badge tone="neutral" style={{marginLeft: "auto"}}>
                                                {t("롤백됨", "Reverted")}
                                            </Badge>
                                        )}
                                    </div>
                                    <p className="ma-item-desc" style={{color: "var(--ds-text-secondary)", margin: 0}}>
                                        {rec.summary}
                                    </p>
                                </div>
                            ))}
                        </div>
                    )
                )}
            </div>
        </div>
    );
}
