import type {RefObject} from "react";
import {Search} from "lucide-react";

export interface CommandPaletteAction {
    id: string;
    label: string;
    hint: string;
    keywords?: string;
    run: () => void;
}

export interface CommandPaletteModalProps {
    query: string;
    activeIndex: number;
    actions: CommandPaletteAction[];
    inputRef: RefObject<HTMLInputElement | null>;
    onChangeQuery: (value: string) => void;
    onChangeIndex: (next: number) => void;
    onClose: () => void;
}

export function CommandPaletteModal({
    query,
    activeIndex,
    actions,
    inputRef,
    onChangeQuery,
    onChangeIndex,
    onClose,
}: CommandPaletteModalProps) {
    return (
        <div className="cmdk-backdrop no-print" onClick={onClose}>
            <div
                className="cmdk-modal"
                role="dialog"
                aria-label="빠른 명령 팔레트"
                onClick={e => e.stopPropagation()}
                style={{
                    background: "var(--ds-bg-surface)",
                    border: "1px solid var(--ds-border)",
                    borderRadius: "var(--ds-radius-lg)",
                    boxShadow: "var(--ds-shadow-modal)",
                    color: "var(--ds-text)",
                }}
            >
                <div
                    className="cmdk-input-row"
                    style={{
                        borderBottom: "1px solid var(--ds-border)",
                        background: "var(--ds-bg-surface)",
                    }}
                >
                    <Search size={15} style={{color: "var(--ds-text-muted)", flexShrink: 0}} />
                    <input
                        ref={inputRef}
                        className="cmdk-input"
                        style={{color: "var(--ds-text)", background: "transparent"}}
                        value={query}
                        onChange={e => {
                            onChangeQuery(e.target.value);
                            onChangeIndex(0);
                        }}
                        onKeyDown={e => {
                            if (e.key === "ArrowDown" && actions.length > 0) {
                                e.preventDefault();
                                onChangeIndex((activeIndex + 1) % actions.length);
                            } else if (e.key === "ArrowUp" && actions.length > 0) {
                                e.preventDefault();
                                onChangeIndex((activeIndex - 1 + actions.length) % actions.length);
                            } else if (e.key === "Enter" && actions.length > 0) {
                                e.preventDefault();
                                const chosen = actions[activeIndex % actions.length];
                                onClose();
                                chosen.run();
                            } else if (e.key === "Escape") {
                                onClose();
                            }
                        }}
                        placeholder="파일 전환, 테마·룩 변경, 시트 바인딩 동기화, Lint, SVG 프리뷰..."
                    />
                    <kbd
                        className="cmdk-kbd"
                        style={{
                            color: "var(--ds-text-muted)",
                            background: "var(--ds-bg-subtle)",
                            border: "1px solid var(--ds-border)",
                            borderRadius: "var(--ds-radius-xs)",
                        }}
                    >
                        ESC
                    </kbd>
                </div>
                <div className="cmdk-list" role="listbox" style={{background: "var(--ds-bg-surface)"}}>
                    {actions.length === 0 ? (
                        <div className="cmdk-empty" style={{color: "var(--ds-text-muted)"}}>
                            일치하는 명령이 없습니다.
                        </div>
                    ) : (
                        actions.map((item, idx) => {
                            const isActive = idx === activeIndex % actions.length;
                            return (
                                <button
                                    key={item.id}
                                    type="button"
                                    role="option"
                                    aria-selected={isActive}
                                    className={`cmdk-item ${isActive ? "active" : ""}`}
                                    style={{
                                        background: isActive ? "var(--ds-bg-subtle)" : "transparent",
                                        color: "var(--ds-text)",
                                        borderRadius: "var(--ds-radius-sm)",
                                    }}
                                    onMouseEnter={() => onChangeIndex(idx)}
                                    onClick={() => {
                                        onClose();
                                        item.run();
                                    }}
                                >
                                    <span className="cmdk-item-label" style={{color: "var(--ds-text)"}}>
                                        {item.label}
                                    </span>
                                    <span className="cmdk-item-hint" style={{color: "var(--ds-text-muted)"}}>
                                        {item.hint}
                                    </span>
                                </button>
                            );
                        })
                    )}
                </div>
            </div>
        </div>
    );
}
