import {useEffect, useRef, useState} from "react";
import type {ButtonHTMLAttributes, CSSProperties, InputHTMLAttributes, ReactNode} from "react";
import {Check, ChevronDown} from "lucide-react";

export type ButtonVariant = "primary" | "secondary" | "subtle" | "ghost" | "danger";
export type ButtonSize = "xs" | "sm" | "md";

export interface ButtonProps extends ButtonHTMLAttributes<HTMLButtonElement> {
    variant?: ButtonVariant;
    size?: ButtonSize;
    active?: boolean;
    icon?: ReactNode;
    rightIcon?: ReactNode;
}

export function Button({
    variant = "secondary",
    size = "sm",
    active = false,
    icon,
    rightIcon,
    className = "",
    children,
    type = "button",
    ...rest
}: ButtonProps) {
    const classes = [
        "ds-btn",
        `ds-btn-${variant}`,
        size !== "sm" ? `ds-btn-${size}` : "",
        active ? "is-active" : "",
        className,
    ]
        .filter(Boolean)
        .join(" ");
    return (
        <button type={type} className={classes} {...rest}>
            {icon}
            {children}
            {rightIcon}
        </button>
    );
}

export interface IconButtonProps extends ButtonHTMLAttributes<HTMLButtonElement> {
    size?: "xs" | "sm";
    bordered?: boolean;
    active?: boolean;
    dot?: "success" | "warn" | "danger" | "dark" | false;
}

export function IconButton({
    size = "sm",
    bordered = false,
    active = false,
    dot = false,
    className = "",
    children,
    type = "button",
    ...rest
}: IconButtonProps) {
    const classes = [
        "ds-icon-btn",
        size === "xs" ? "ds-icon-btn-xs" : "",
        bordered ? "is-bordered" : "",
        active ? "is-active" : "",
        className,
    ]
        .filter(Boolean)
        .join(" ");
    return (
        <button type={type} className={classes} {...rest}>
            {children}
            {dot && (
                <span
                    className={`ds-dot ds-dot-${dot}`}
                    style={{
                        position: "absolute",
                        top: 4,
                        right: 4,
                        width: 6,
                        height: 6,
                        boxShadow: "0 0 0 1.5px var(--ds-bg-surface)",
                    }}
                />
            )}
        </button>
    );
}

export type BadgeTone = "neutral" | "dark" | "success" | "warn" | "danger";

export interface BadgeProps {
    tone?: BadgeTone;
    dot?: boolean;
    mono?: boolean;
    className?: string;
    style?: CSSProperties;
    children: ReactNode;
}

export function Badge({tone = "neutral", dot = false, mono = false, className = "", style, children}: BadgeProps) {
    const classes = [
        "ds-badge",
        tone !== "neutral" ? `ds-badge-${tone}` : "",
        mono ? "ds-badge-mono" : "",
        className,
    ]
        .filter(Boolean)
        .join(" ");
    const dotClass =
        tone === "success"
            ? "ds-dot-success"
            : tone === "warn"
              ? "ds-dot-warn"
              : tone === "danger"
                ? "ds-dot-danger"
                : tone === "dark"
                  ? "ds-dot-dark"
                  : "";
    return (
        <span className={classes} style={style}>
            {dot && <span className={`ds-dot ${dotClass}`} />}
            {children}
        </span>
    );
}

export interface SegmentedOption<T extends string> {
    value: T;
    label: ReactNode;
    icon?: ReactNode;
    badge?: string | number;
    dot?: "warn" | "danger" | "success" | false;
    title?: string;
}

export function SegmentedControl<T extends string>({
    options,
    value,
    onChange,
    fullWidth = false,
    ariaLabel,
}: {
    options: Array<SegmentedOption<T>>;
    value: T;
    onChange: (next: T) => void;
    fullWidth?: boolean;
    ariaLabel?: string;
}) {
    return (
        <div
            className="ds-segmented"
            role="tablist"
            aria-label={ariaLabel}
            style={fullWidth ? {display: "grid", gridTemplateColumns: `repeat(${options.length}, minmax(0, 1fr))`, width: "100%"} : undefined}
        >
            {options.map(opt => {
                const isActive = opt.value === value;
                return (
                    <button
                        key={opt.value}
                        type="button"
                        role="tab"
                        aria-selected={isActive}
                        title={opt.title}
                        className={`ds-segmented-item ${isActive ? "is-active" : ""}`}
                        onClick={() => onChange(opt.value)}
                    >
                        {opt.icon}
                        <span>{opt.label}</span>
                        {opt.badge !== undefined && (
                            <span style={{fontSize: 10.5, color: "var(--ds-text-muted)", fontVariantNumeric: "tabular-nums"}}>
                                {opt.badge}
                            </span>
                        )}
                        {opt.dot && <span className={`ds-dot ds-dot-${opt.dot}`} />}
                    </button>
                );
            })}
        </div>
    );
}

export function Toolbar({
    left,
    center,
    right,
    className = "",
    style,
}: {
    left?: ReactNode;
    center?: ReactNode;
    right?: ReactNode;
    className?: string;
    style?: CSSProperties;
}) {
    return (
        <div className={`ds-toolbar ${className}`} style={style}>
            <div className="ds-toolbar-group">{left}</div>
            {center ? <div className="ds-toolbar-group">{center}</div> : null}
            <div className="ds-toolbar-group" style={{flexShrink: 0}}>
                {right}
            </div>
        </div>
    );
}

export function ToolbarDivider() {
    return <span className="ds-toolbar-divider" aria-hidden="true" />;
}

export type DropdownMenuEntry =
    | {type: "label"; label: string}
    | {type: "separator"}
    | {
          type?: "item";
          id: string;
          label: string;
          icon?: ReactNode;
          hint?: string;
          active?: boolean;
          checked?: boolean;
          danger?: boolean;
          disabled?: boolean;
          testId?: string;
          onSelect: () => void;
      };

export function DropdownMenu({
    trigger,
    items,
    align = "right",
    width = 224,
    menuTestId,
}: {
    trigger: (args: {open: boolean; toggle: () => void}) => ReactNode;
    items: DropdownMenuEntry[];
    align?: "left" | "right";
    width?: number;
    menuTestId?: string;
}) {
    const [open, setOpen] = useState(false);
    const wrapRef = useRef<HTMLDivElement | null>(null);

    useEffect(() => {
        if (!open) return;
        const onDown = (e: MouseEvent) => {
            if (wrapRef.current && !wrapRef.current.contains(e.target as Node)) {
                setOpen(false);
            }
        };
        const onKey = (e: KeyboardEvent) => {
            if (e.key === "Escape") setOpen(false);
        };
        document.addEventListener("mousedown", onDown);
        window.addEventListener("keydown", onKey);
        return () => {
            document.removeEventListener("mousedown", onDown);
            window.removeEventListener("keydown", onKey);
        };
    }, [open]);

    return (
        <div ref={wrapRef} className="ds-menu-wrap">
            {trigger({open, toggle: () => setOpen(o => !o)})}
            {open && (
                <div
                    className="ds-popover"
                    role="menu"
                    data-testid={menuTestId}
                    style={{
                        width,
                        ...(align === "right" ? {right: 0} : {left: 0}),
                    }}
                >
                    {items.map((entry, idx) => {
                        if (entry.type === "separator") {
                            return <div key={`sep-${idx}`} className="ds-menu-sep" role="separator" />;
                        }
                        if (entry.type === "label") {
                            return (
                                <div key={`lbl-${idx}`} className="ds-menu-label">
                                    {entry.label}
                                </div>
                            );
                        }
                        return (
                            <button
                                key={entry.id}
                                type="button"
                                role="menuitem"
                                data-testid={entry.testId}
                                disabled={entry.disabled}
                                className={`ds-menu-item ${entry.active ? "is-active" : ""} ${entry.danger ? "is-danger" : ""}`}
                                onClick={() => {
                                    setOpen(false);
                                    entry.onSelect();
                                }}
                            >
                                <span className="ds-menu-item-left">
                                    {entry.icon}
                                    <span>{entry.label}</span>
                                </span>
                                <span className="ds-menu-item-hint" style={{display: "inline-flex", alignItems: "center", gap: 4}}>
                                    {entry.hint}
                                    {entry.checked ? <Check size={12} /> : null}
                                </span>
                            </button>
                        );
                    })}
                </div>
            )}
        </div>
    );
}

export interface SelectOption<T extends string = string> {
    value: T;
    label: string;
}

export function Select<T extends string = string>({
    value,
    onChange,
    options,
    ghost = false,
    ariaLabel,
    style,
    testId,
}: {
    value: T;
    onChange: (next: T) => void;
    options: Array<SelectOption<T>>;
    ghost?: boolean;
    ariaLabel?: string;
    style?: CSSProperties;
    testId?: string;
}) {
    return (
        <span className="ds-select-wrap" style={style}>
            <select
                aria-label={ariaLabel}
                data-testid={testId}
                value={value}
                onChange={e => onChange(e.target.value as T)}
                className={`ds-select ${ghost ? "ds-select-ghost" : ""}`}
                style={style?.width ? {width: "100%"} : undefined}
            >
                {options.map(opt => (
                    <option key={opt.value} value={opt.value}>
                        {opt.label}
                    </option>
                ))}
            </select>
            <span className="ds-select-chevron" aria-hidden="true">
                <ChevronDown size={12} />
            </span>
        </span>
    );
}

export function Input({className = "", ...rest}: InputHTMLAttributes<HTMLInputElement>) {
    return <input className={`ds-input ${className}`} {...rest} />;
}
