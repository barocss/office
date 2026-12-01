import {useEffect, useMemo, useState} from "react";
import {
    ArrowDown,
    ArrowUp,
    ArrowUpRight,
    BarChart3,
    Check,
    CheckCircle2,
    Copy,
    Database,
    Download,
    Eye,
    FileSpreadsheet,
    GitBranch,
    Link2,
    Plus,
    Send,
    SlidersHorizontal,
    Star,
    Trash2,
} from "lucide-react";
import type {DocUnit, Workspace} from "@barocss/office-core";
import {createOffice, isFieldVisible} from "@barocss/office-sdk";
import type {FormConditionOp, FormField, FormFieldType} from "@barocss/office-sdk";
import {useLocale} from "../lib/i18n.ts";

interface FormStageProps {
    workspace: Workspace;
    unit: DocUnit;
    onOpenSheet: (sheetUnitId: string) => void;
    onOpenDatabase?: (dbUnitId: string) => void;
    onMutated: () => void;
}

type FormMode = "builder" | "preview" | "responses";

const FIELD_TYPES: Array<{type: FormFieldType; labelKo: string; labelEn: string}> = [
    {type: "text", labelKo: "단답형", labelEn: "Short text"},
    {type: "textarea", labelKo: "장문형", labelEn: "Long text"},
    {type: "number", labelKo: "숫자", labelEn: "Number"},
    {type: "select", labelKo: "단일 선택", labelEn: "Select"},
    {type: "checkbox", labelKo: "체크박스", labelEn: "Checkbox"},
    {type: "date", labelKo: "날짜", labelEn: "Date"},
    {type: "rating", labelKo: "별점 (1-5)", labelEn: "Rating (1-5)"},
];

const CONDITION_OPS: Array<{op: FormConditionOp; labelKo: string; labelEn: string}> = [
    {op: "equals", labelKo: "같음 (=)", labelEn: "equals (=)"},
    {op: "not_equals", labelKo: "같지 않음 (≠)", labelEn: "not equals (≠)"},
    {op: "lte", labelKo: "이하 (≤)", labelEn: "≤"},
    {op: "gte", labelKo: "이상 (≥)", labelEn: "≥"},
    {op: "contains", labelKo: "포함", labelEn: "contains"},
];

export default function FormStage({workspace, unit, onOpenSheet, onOpenDatabase, onMutated}: FormStageProps) {
    const {locale, t} = useLocale();
    const initialFillMode =
        typeof window !== "undefined" && new URLSearchParams(window.location.search).get("mode") === "fill";
    const [standaloneFill, setStandaloneFill] = useState(initialFillMode);
    const [mode, setMode] = useState<FormMode>(initialFillMode ? "preview" : "builder");
    const [rev, setRev] = useState(0);
    const [answers, setAnswers] = useState<Record<string, string | number | boolean>>({});
    const [submitErr, setSubmitErr] = useState("");
    const [copiedLink, setCopiedLink] = useState(false);
    const [openLogicIds, setOpenLogicIds] = useState<Record<string, boolean>>({});
    const [lastSubmit, setLastSubmit] = useState<{
        rowIndex: number;
        targetSheetId: string;
        targetDatabaseId?: string;
        recordId?: string;
        syncedBindings: number;
    } | null>(null);

    const form = useMemo(() => createOffice(workspace).form(unit.id), [workspace, unit.id, rev]);
    const spec = useMemo(() => form.getSpec(), [form, rev]);
    const responses = useMemo(() => form.listResponses(), [form, rev]);
    const summary = useMemo(() => form.getSummary(), [form, rev]);
    const sheetUnits = useMemo(() => workspace.listUnits().filter(u => u.kind === "sheet"), [workspace, rev]);
    const dbUnits = useMemo(() => workspace.listUnits().filter(u => u.kind === "database"), [workspace, rev]);
    const isTargetDb = form.getTargetKind() === "database";

    const handleOpenTarget = (targetId: string) => {
        const meta = workspace.getUnitMeta(targetId);
        const targetIsDb = meta ? meta.kind === "database" : targetId.startsWith("db-");
        if (targetIsDb) {
            form.ensureTargetDatabase();
            if (onOpenDatabase) {
                onOpenDatabase(targetId);
            } else if (typeof window !== "undefined") {
                const base = (
                    (import.meta as unknown as {env?: {BASE_URL?: string}}).env?.BASE_URL ?? "/"
                ).replace(/\/+$/, "");
                const nextPath = `${base}/database/${encodeURIComponent(targetId)}`;
                window.history.pushState({}, "", nextPath);
                window.dispatchEvent(new PopStateEvent("popstate"));
            } else {
                onOpenSheet(targetId);
            }
            return;
        }
        form.ensureTargetSheet();
        onOpenSheet(targetId);
    };

    useEffect(() => {
        if (standaloneFill) setMode("preview");
    }, [standaloneFill]);

    const refresh = () => {
        setRev(r => r + 1);
        onMutated();
    };

    const handleAddField = (type: FormFieldType) => {
        const meta = FIELD_TYPES.find(f => f.type === type);
        form.addField({
            label: locale === "en" ? meta?.labelEn ?? "New Field" : `${meta?.labelKo ?? "새 질문"} ${spec.fields.length + 1}`,
            type,
            required: false,
            options: type === "select" ? [t("옵션 A", "Option A"), t("옵션 B", "Option B"), t("옵션 C", "Option C")] : undefined,
        });
        if (isTargetDb) {
            form.ensureTargetDatabase();
        } else {
            form.ensureTargetSheet();
        }
        refresh();
    };

    const handleSubmit = (e: React.FormEvent) => {
        e.preventDefault();
        setSubmitErr("");
        try {
            const res = form.submitResponse(answers);
            setLastSubmit(res);
            setAnswers({});
            refresh();
        } catch (err) {
            setSubmitErr(err instanceof Error ? err.message : String(err));
        }
    };

    const handleCopyFillLink = () => {
        if (typeof window === "undefined") return;
        const url = new URL(window.location.href);
        url.searchParams.set("mode", "fill");
        navigator.clipboard?.writeText(url.toString()).catch(() => {});
        setCopiedLink(true);
        setTimeout(() => setCopiedLink(false), 1800);
    };

    const handleExportCsv = () => {
        const csv = form.exportResponsesCsv();
        const blob = new Blob([`\uFEFF${csv}`], {type: "text/csv;charset=utf-8"});
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url;
        a.download = `${unit.id}-responses.csv`;
        a.click();
        URL.revokeObjectURL(url);
    };

    const visiblePreviewFields = spec.fields.filter(f => isFieldVisible(f, answers));

    return (
        <div className="form-stage-root">
            {/* Sub-header Mode Bar (hidden in standalone respondent fill mode) */}
            {!standaloneFill ? (
                <div className="form-stage-bar">
                    <div className="form-mode-tabs" role="tablist">
                        <button
                            type="button"
                            role="tab"
                            aria-selected={mode === "builder"}
                            className={`form-mode-tab ${mode === "builder" ? "active" : ""}`}
                            onClick={() => setMode("builder")}
                        >
                            <SlidersHorizontal size={13} />
                            <span>{t("폼 빌더", "Builder")}</span>
                        </button>
                        <button
                            type="button"
                            role="tab"
                            aria-selected={mode === "preview"}
                            className={`form-mode-tab ${mode === "preview" ? "active" : ""}`}
                            onClick={() => {
                                setLastSubmit(null);
                                setSubmitErr("");
                                setMode("preview");
                            }}
                        >
                            <Eye size={13} />
                            <span>{t("응답 제출 미리보기", "Live Preview")}</span>
                        </button>
                        <button
                            type="button"
                            role="tab"
                            aria-selected={mode === "responses"}
                            className={`form-mode-tab ${mode === "responses" ? "active" : ""}`}
                            onClick={() => setMode("responses")}
                        >
                            <BarChart3 size={13} />
                            <span>{t(`응답 분석 (${responses.length})`, `Analytics (${responses.length})`)}</span>
                        </button>
                    </div>

                    <div className="form-bar-right">
                        {form.isNativeFormSchema && (
                            <span
                                style={{
                                    fontSize: 10.5,
                                    fontFamily: "ui-monospace, Menlo, monospace",
                                    padding: "3px 7px",
                                    borderRadius: 999,
                                    border: "1px solid #e4e4e7",
                                    background: "#fafafa",
                                    color: "#52525b",
                                }}
                                title={t("필드 단위 CRDT 스키마(OFFICE_FORM_SCHEMA)로 저장됨", "Backed by native field-level CRDT OFFICE_FORM_SCHEMA")}
                            >
                                CRDT Form v2
                            </span>
                        )}
                        <label className="form-target-sheet-select">
                            {isTargetDb ? <Database size={13} color="#52525b" /> : <FileSpreadsheet size={13} color="#52525b" />}
                            <span>{t("적재 대상:", "Target:")}</span>
                            <select
                                value={spec.targetSheetId}
                                onChange={e => {
                                    const nextId = e.target.value;
                                    const nextIsDb =
                                        dbUnits.some(d => d.id === nextId) ||
                                        workspace.getUnitMeta(nextId)?.kind === "database" ||
                                        nextId.startsWith("db-");
                                    form.setSpec(
                                        nextIsDb
                                            ? {targetDatabaseId: nextId, targetSheetId: nextId}
                                            : {targetSheetId: nextId, targetDatabaseId: ""},
                                    );
                                    if (nextIsDb) {
                                        form.ensureTargetDatabase();
                                    } else {
                                        form.ensureTargetSheet();
                                    }
                                    refresh();
                                }}
                            >
                                {!sheetUnits.some(s => s.id === spec.targetSheetId) &&
                                    !dbUnits.some(d => d.id === spec.targetSheetId) && (
                                        <option value={spec.targetSheetId}>{spec.targetSheetId}</option>
                                    )}
                                {sheetUnits.length > 0 && (
                                    <optgroup label="Sheets">
                                        {sheetUnits.map(s => (
                                            <option key={s.id} value={s.id}>
                                                {s.title} ({s.id})
                                            </option>
                                        ))}
                                    </optgroup>
                                )}
                                {dbUnits.length > 0 && (
                                    <optgroup label="Databases">
                                        {dbUnits.map(d => (
                                            <option key={d.id} value={d.id}>
                                                {d.title} ({d.id})
                                            </option>
                                        ))}
                                    </optgroup>
                                )}
                            </select>
                        </label>
                        <button
                            type="button"
                            className="form-open-sheet-btn"
                            onClick={handleCopyFillLink}
                            title={t("응답자 전용 제출 URL 복사 (?mode=fill)", "Copy respondent-only fill link (?mode=fill)")}
                        >
                            {copiedLink ? <Check size={12} /> : <Link2 size={12} />}
                            <span>{copiedLink ? t("복사됨", "Copied") : t("제출 링크", "Share Fill")}</span>
                        </button>
                        <button
                            type="button"
                            className="form-open-sheet-btn"
                            onClick={() => setStandaloneFill(true)}
                            title={t("응답자 전용 화면으로 보기", "Switch to standalone respondent fill view")}
                        >
                            <Eye size={12} />
                            <span>{t("응답자 뷰", "Fill View")}</span>
                        </button>
                        <button
                            type="button"
                            className="form-open-sheet-btn"
                            onClick={() => handleOpenTarget(spec.targetSheetId)}
                        >
                            <span>{isTargetDb ? t("DB 열기", "Open DB") : t("시트 열기", "Open Sheet")}</span>
                            <ArrowUpRight size={13} />
                        </button>
                    </div>
                </div>
            ) : (
                <div className="form-stage-bar" style={{justifyContent: "space-between"}}>
                    <span className="form-meta-label" style={{fontFamily: "ui-monospace, Menlo, monospace"}}>
                        {t("응답자 전용 제출 모드 (?mode=fill)", "Standalone Respondent Mode (?mode=fill)")}
                    </span>
                    <button
                        type="button"
                        className="form-open-sheet-btn"
                        onClick={() => setStandaloneFill(false)}
                    >
                        <SlidersHorizontal size={12} />
                        <span>{t("빌더로 돌아가기", "Back to Builder")}</span>
                    </button>
                </div>
            )}

            {/* Main Centered Canvas */}
            <div className="form-stage-scroll">
                <div className="form-stage-container">
                    {mode === "builder" && !standaloneFill && (
                        <>
                            {/* Header Card */}
                            <section className="form-card form-card-header">
                                <input
                                    className="form-title-input"
                                    value={spec.title}
                                    onChange={e => {
                                        form.setSpec({title: e.target.value});
                                        refresh();
                                    }}
                                    placeholder={t("폼 제목을 입력하세요", "Form title")}
                                />
                                <textarea
                                    className="form-desc-input"
                                    rows={2}
                                    value={spec.description}
                                    onChange={e => {
                                        form.setSpec({description: e.target.value});
                                        refresh();
                                    }}
                                    placeholder={t("폼 설명을 입력하세요", "Form description")}
                                />
                            </section>

                            {/* Field List */}
                            <div className="form-fields-stack">
                                {spec.fields.map((field: FormField, idx: number) => {
                                    const priorFields = spec.fields.slice(0, idx);
                                    const hasLogic = Boolean(field.conditionFieldId);
                                    const logicOpen = Boolean(openLogicIds[field.id]) || hasLogic;
                                    return (
                                        <div key={field.id} className="form-card form-field-card">
                                            <div className="form-field-row-top">
                                                <span className="form-field-index">{String(idx + 1).padStart(2, "0")}</span>
                                                <input
                                                    className="form-field-label-input"
                                                    value={field.label}
                                                    onChange={e => {
                                                        form.updateField(field.id, {label: e.target.value});
                                                        refresh();
                                                    }}
                                                    placeholder={t("질문 제목", "Field label")}
                                                />
                                                <select
                                                    className="form-field-type-select"
                                                    value={field.type}
                                                    onChange={e => {
                                                        const nextType = e.target.value as FormFieldType;
                                                        form.updateField(field.id, {
                                                            type: nextType,
                                                            options:
                                                                nextType === "select" && !field.options?.length
                                                                    ? [t("옵션 A", "Option A"), t("옵션 B", "Option B")]
                                                                    : field.options,
                                                        });
                                                        refresh();
                                                    }}
                                                >
                                                    {FIELD_TYPES.map(ft => (
                                                        <option key={ft.type} value={ft.type}>
                                                            {locale === "en" ? ft.labelEn : ft.labelKo}
                                                        </option>
                                                    ))}
                                                </select>
                                            </div>

                                            {field.type === "select" && (
                                                <div className="form-options-editor">
                                                    <span className="form-meta-label">{t("선택 옵션 (쉼표로 구분)", "Options (comma-separated)")}</span>
                                                    <input
                                                        className="form-field-sub-input"
                                                        value={(field.options ?? []).join(", ")}
                                                        onChange={e => {
                                                            const opts = e.target.value
                                                                .split(",")
                                                                .map(s => s.trim())
                                                                .filter(Boolean);
                                                            form.updateField(field.id, {options: opts});
                                                            refresh();
                                                        }}
                                                        placeholder="제품 피드백, 도입 문의, 기술 지원"
                                                    />
                                                </div>
                                            )}

                                            {(field.type === "text" || field.type === "textarea" || field.type === "number") && (
                                                <div style={{display: "flex", gap: 8, flexWrap: "wrap"}}>
                                                    <input
                                                        className="form-field-sub-input"
                                                        style={{flex: 2, minWidth: 180}}
                                                        value={field.placeholder ?? ""}
                                                        onChange={e => {
                                                            form.updateField(field.id, {placeholder: e.target.value});
                                                            refresh();
                                                        }}
                                                        placeholder={t("입력 안내 문구 (placeholder)...", "Placeholder text...")}
                                                    />
                                                    {field.type === "text" && (
                                                        <input
                                                            className="form-field-sub-input"
                                                            style={{flex: 1, minWidth: 140, fontFamily: "ui-monospace, Menlo, monospace", fontSize: 11.5}}
                                                            value={field.pattern ?? ""}
                                                            onChange={e => {
                                                                form.updateField(field.id, {pattern: e.target.value});
                                                                refresh();
                                                            }}
                                                            placeholder={t("정규식 검증 (선택, 예: ^.+@.+)", "Regex pattern (optional)")}
                                                        />
                                                    )}
                                                </div>
                                            )}

                                            {/* Conditional Visibility Rule Editor (v1.4.0) */}
                                            {logicOpen && priorFields.length > 0 && (
                                                <div
                                                    style={{
                                                        display: "flex",
                                                        flexWrap: "wrap",
                                                        alignItems: "center",
                                                        gap: 6,
                                                        padding: "8px 10px",
                                                        borderRadius: 6,
                                                        background: "#fafafa",
                                                        border: "1px dashed #d4d4d8",
                                                        fontSize: 12,
                                                    }}
                                                >
                                                    <GitBranch size={12} color="#52525b" />
                                                    <span style={{fontWeight: 600, color: "#3f3f46"}}>
                                                        {t("표시 조건:", "Show when:")}
                                                    </span>
                                                    <select
                                                        className="form-field-type-select"
                                                        style={{fontSize: 11.5, padding: "3px 6px"}}
                                                        value={field.conditionFieldId ?? ""}
                                                        onChange={e => {
                                                            form.updateField(field.id, {
                                                                conditionFieldId: e.target.value || undefined,
                                                                conditionOp: field.conditionOp ?? "equals",
                                                            });
                                                            refresh();
                                                        }}
                                                    >
                                                        <option value="">{t("항상 표시", "Always visible")}</option>
                                                        {priorFields.map(pf => (
                                                            <option key={pf.id} value={pf.id}>
                                                                {pf.label}
                                                            </option>
                                                        ))}
                                                    </select>
                                                    {field.conditionFieldId && (
                                                        <>
                                                            <select
                                                                className="form-field-type-select"
                                                                style={{fontSize: 11.5, padding: "3px 6px"}}
                                                                value={field.conditionOp ?? "equals"}
                                                                onChange={e => {
                                                                    form.updateField(field.id, {
                                                                        conditionOp: e.target.value as FormConditionOp,
                                                                    });
                                                                    refresh();
                                                                }}
                                                            >
                                                                {CONDITION_OPS.map(o => (
                                                                    <option key={o.op} value={o.op}>
                                                                        {locale === "en" ? o.labelEn : o.labelKo}
                                                                    </option>
                                                                ))}
                                                            </select>
                                                            <input
                                                                className="form-field-sub-input"
                                                                style={{width: 110, padding: "3px 8px", fontSize: 11.5}}
                                                                value={field.conditionValue ?? ""}
                                                                onChange={e => {
                                                                    form.updateField(field.id, {conditionValue: e.target.value});
                                                                    refresh();
                                                                }}
                                                                placeholder={t("비교 값 (예: 3)", "Value (e.g. 3)")}
                                                            />
                                                        </>
                                                    )}
                                                </div>
                                            )}

                                            <div className="form-field-footer">
                                                <div style={{display: "flex", alignItems: "center", gap: 12}}>
                                                    <label className="form-req-toggle">
                                                        <input
                                                            type="checkbox"
                                                            checked={Boolean(field.required)}
                                                            onChange={e => {
                                                                form.updateField(field.id, {required: e.target.checked});
                                                                refresh();
                                                            }}
                                                        />
                                                        <span>{t("필수 입력", "Required")}</span>
                                                    </label>
                                                    {priorFields.length > 0 && (
                                                        <button
                                                            type="button"
                                                            className="form-icon-btn"
                                                            style={{
                                                                width: "auto",
                                                                padding: "2px 8px",
                                                                gap: 4,
                                                                fontSize: 11,
                                                                color: hasLogic ? "#09090b" : "#71717a",
                                                                borderColor: hasLogic ? "#09090b" : undefined,
                                                            }}
                                                            onClick={() =>
                                                                setOpenLogicIds(prev => ({...prev, [field.id]: !logicOpen}))
                                                            }
                                                        >
                                                            <GitBranch size={11} />
                                                            <span>{hasLogic ? t("조건 활성", "Logic active") : t("조건부 분기", "Add logic")}</span>
                                                        </button>
                                                    )}
                                                </div>
                                                <div className="form-field-actions">
                                                    <button
                                                        type="button"
                                                        className="form-icon-btn"
                                                        disabled={idx === 0}
                                                        onClick={() => {
                                                            form.moveField(idx, idx - 1);
                                                            refresh();
                                                        }}
                                                        title={t("위로 이동", "Move up")}
                                                    >
                                                        <ArrowUp size={13} />
                                                    </button>
                                                    <button
                                                        type="button"
                                                        className="form-icon-btn"
                                                        disabled={idx === spec.fields.length - 1}
                                                        onClick={() => {
                                                            form.moveField(idx, idx + 1);
                                                            refresh();
                                                        }}
                                                        title={t("아래로 이동", "Move down")}
                                                    >
                                                        <ArrowDown size={13} />
                                                    </button>
                                                    <button
                                                        type="button"
                                                        className="form-icon-btn"
                                                        onClick={() => {
                                                            form.addField({
                                                                label: `${field.label} (복사)`,
                                                                type: field.type,
                                                                required: field.required,
                                                                placeholder: field.placeholder,
                                                                options: field.options ? [...field.options] : undefined,
                                                                pattern: field.pattern,
                                                                conditionFieldId: field.conditionFieldId,
                                                                conditionOp: field.conditionOp,
                                                                conditionValue: field.conditionValue,
                                                            });
                                                            refresh();
                                                        }}
                                                        title={t("항목 복제", "Duplicate")}
                                                    >
                                                        <Copy size={13} />
                                                    </button>
                                                    <button
                                                        type="button"
                                                        className="form-icon-btn danger"
                                                        onClick={() => {
                                                            form.removeField(field.id);
                                                            refresh();
                                                        }}
                                                        title={t("항목 삭제", "Delete")}
                                                    >
                                                        <Trash2 size={13} />
                                                    </button>
                                                </div>
                                            </div>
                                        </div>
                                    );
                                })}
                            </div>

                            {/* Add Field Bar */}
                            <section className="form-add-bar">
                                <span className="form-meta-label">
                                    <Plus size={12} /> {t("질문 항목 추가", "Add Field")}
                                </span>
                                <div className="form-add-pills">
                                    {FIELD_TYPES.map(ft => (
                                        <button
                                            key={ft.type}
                                            type="button"
                                            className="form-add-pill"
                                            onClick={() => handleAddField(ft.type)}
                                        >
                                            + {locale === "en" ? ft.labelEn : ft.labelKo}
                                        </button>
                                    ))}
                                </div>
                            </section>
                        </>
                    )}

                    {mode === "preview" && (
                        <form className="form-card form-live-form" onSubmit={handleSubmit}>
                            <div className="form-live-header">
                                <h1>{spec.title}</h1>
                                {spec.description && <p>{spec.description}</p>}
                            </div>

                            {lastSubmit && (
                                <div className="form-submit-banner">
                                    <CheckCircle2 size={16} color="#059669" />
                                    <div style={{flex: 1}}>
                                        <strong>
                                            {lastSubmit.targetDatabaseId
                                                ? t(
                                                      `응답이 ${lastSubmit.targetDatabaseId} 데이터베이스의 새 레코드(${lastSubmit.rowIndex}번째)로 저장되었습니다.`,
                                                      `Saved response as record #${lastSubmit.rowIndex} in database ${lastSubmit.targetDatabaseId}.`,
                                                  )
                                                : t(
                                                      `응답이 ${lastSubmit.targetSheetId} 시트의 ${lastSubmit.rowIndex + 1}행에 저장되었습니다.`,
                                                      `Saved response to row ${lastSubmit.rowIndex + 1} of ${lastSubmit.targetSheetId}.`,
                                                  )}
                                        </strong>
                                        {lastSubmit.syncedBindings > 0 && (
                                            <span>
                                                {t(
                                                    ` · 연결된 문서/슬라이드 바인딩 ${lastSubmit.syncedBindings}건 자동 갱신됨`,
                                                    ` · Synced ${lastSubmit.syncedBindings} cross-doc bindings`,
                                                )}
                                            </span>
                                        )}
                                    </div>
                                    {!standaloneFill && (
                                        <button
                                            type="button"
                                            className="form-open-sheet-btn"
                                            onClick={() => handleOpenTarget(lastSubmit.targetDatabaseId || lastSubmit.targetSheetId)}
                                        >
                                            {lastSubmit.targetDatabaseId ? t("DB 확인", "View DB") : t("시트 확인", "View Sheet")}{" "}
                                            <ArrowUpRight size={12} />
                                        </button>
                                    )}
                                </div>
                            )}

                            {submitErr && <div className="form-error-banner">{submitErr}</div>}

                            <div className="form-live-fields">
                                {visiblePreviewFields.map(field => {
                                    const val = answers[field.id];
                                    return (
                                        <div key={field.id} className="form-live-field">
                                            <label className="form-live-label" style={{display: "flex", alignItems: "center", gap: 6}}>
                                                <span>{field.label}</span>
                                                {field.required && <span className="form-req-star">*</span>}
                                                {field.conditionFieldId && (
                                                    <span
                                                        style={{
                                                            fontSize: 10,
                                                            padding: "1px 6px",
                                                            borderRadius: 999,
                                                            background: "#f4f4f5",
                                                            color: "#52525b",
                                                            border: "1px solid #e4e4e7",
                                                        }}
                                                    >
                                                        {t("조건부 질문", "Conditional")}
                                                    </span>
                                                )}
                                            </label>

                                            {field.type === "text" && (
                                                <input
                                                    type="text"
                                                    className="form-live-input"
                                                    value={String(val ?? "")}
                                                    placeholder={field.placeholder ?? ""}
                                                    onChange={e => setAnswers(prev => ({...prev, [field.id]: e.target.value}))}
                                                />
                                            )}
                                            {field.type === "textarea" && (
                                                <textarea
                                                    rows={3}
                                                    className="form-live-input"
                                                    value={String(val ?? "")}
                                                    placeholder={field.placeholder ?? ""}
                                                    onChange={e => setAnswers(prev => ({...prev, [field.id]: e.target.value}))}
                                                />
                                            )}
                                            {field.type === "number" && (
                                                <input
                                                    type="number"
                                                    className="form-live-input"
                                                    value={val === undefined ? "" : String(val)}
                                                    placeholder={field.placeholder ?? "0"}
                                                    onChange={e => setAnswers(prev => ({...prev, [field.id]: e.target.value}))}
                                                />
                                            )}
                                            {field.type === "date" && (
                                                <input
                                                    type="date"
                                                    className="form-live-input"
                                                    value={String(val ?? "")}
                                                    onChange={e => setAnswers(prev => ({...prev, [field.id]: e.target.value}))}
                                                />
                                            )}
                                            {field.type === "select" && (
                                                <select
                                                    className="form-live-input"
                                                    value={String(val ?? "")}
                                                    onChange={e => setAnswers(prev => ({...prev, [field.id]: e.target.value}))}
                                                >
                                                    <option value="">{t("선택하세요...", "Choose an option...")}</option>
                                                    {(field.options ?? []).map(opt => (
                                                        <option key={opt} value={opt}>
                                                            {opt}
                                                        </option>
                                                    ))}
                                                </select>
                                            )}
                                            {field.type === "checkbox" && (
                                                <label className="form-req-toggle">
                                                    <input
                                                        type="checkbox"
                                                        checked={Boolean(val)}
                                                        onChange={e => setAnswers(prev => ({...prev, [field.id]: e.target.checked}))}
                                                    />
                                                    <span>{t("동의 / 예", "Yes / Checked")}</span>
                                                </label>
                                            )}
                                            {field.type === "rating" && (
                                                <div className="form-rating-row">
                                                    {[1, 2, 3, 4, 5].map(score => {
                                                        const active = Number(val ?? 0) >= score;
                                                        return (
                                                            <button
                                                                key={score}
                                                                type="button"
                                                                className={`form-star-btn ${active ? "active" : ""}`}
                                                                onClick={() => setAnswers(prev => ({...prev, [field.id]: score}))}
                                                            >
                                                                <Star size={18} fill={active ? "#09090b" : "none"} />
                                                                <span>{score}</span>
                                                            </button>
                                                        );
                                                    })}
                                                </div>
                                            )}
                                        </div>
                                    );
                                })}
                            </div>

                            <div className="form-live-footer">
                                <span className="form-meta-label">
                                    {isTargetDb
                                        ? t(
                                              `제출 시 ${spec.targetSheetId} 데이터베이스에 레코드로 자동 추가됩니다.`,
                                              `Appends directly to database: ${spec.targetSheetId}`,
                                          )
                                        : t(
                                              `제출 시 ${spec.targetSheetId} 시트에 자동 추가됩니다.`,
                                              `Appends directly to sheet: ${spec.targetSheetId}`,
                                          )}
                                </span>
                                <button type="submit" className="site-btn-primary" style={{display: "inline-flex", alignItems: "center", gap: 6}}>
                                    <Send size={13} />
                                    <span>{spec.submitLabel || t("응답 제출", "Submit")}</span>
                                </button>
                            </div>
                        </form>
                    )}

                    {mode === "responses" && !standaloneFill && (
                        <>
                            <section className="form-stats-grid">
                                <div className="form-card form-stat-card">
                                    <span className="form-meta-label">{t("총 응답 수", "TOTAL RESPONSES")}</span>
                                    <strong>{summary.totalResponses}</strong>
                                    <code>{summary.targetSheetId}</code>
                                </div>
                                {summary.fieldStats
                                    .filter(fs => fs.average !== undefined || fs.optionCounts)
                                    .slice(0, 3)
                                    .map(fs => {
                                        const maxOptCount = fs.optionCounts
                                            ? Math.max(1, ...Object.values(fs.optionCounts))
                                            : 1;
                                        const maxRatingCount = fs.ratingDistribution
                                            ? Math.max(1, ...Object.values(fs.ratingDistribution))
                                            : 1;
                                        return (
                                            <div key={fs.fieldId} className="form-card form-stat-card">
                                                <span className="form-meta-label">{fs.label}</span>
                                                {fs.ratingDistribution ? (
                                                    <div style={{display: "flex", flexDirection: "column", gap: 4, marginTop: 4}}>
                                                        <div style={{display: "flex", alignItems: "baseline", gap: 6}}>
                                                            <strong>{fs.average}</strong>
                                                            <span style={{fontSize: 11, color: "#71717a"}}>/ 5.0 ({fs.count})</span>
                                                        </div>
                                                        {["5", "4", "3", "2", "1"].map(star => {
                                                            const cnt = fs.ratingDistribution?.[star] ?? 0;
                                                            const pct = Math.round((cnt / maxRatingCount) * 100);
                                                            return (
                                                                <div key={star} style={{display: "flex", alignItems: "center", gap: 6, fontSize: 11}}>
                                                                    <span style={{width: 18, color: "#52525b"}}>{star}★</span>
                                                                    <div style={{flex: 1, height: 6, borderRadius: 3, background: "#f4f4f5", overflow: "hidden"}}>
                                                                        <div style={{width: `${pct}%`, height: "100%", background: "#09090b"}} />
                                                                    </div>
                                                                    <span style={{width: 16, textAlign: "right", fontFamily: "ui-monospace, Menlo, monospace"}}>{cnt}</span>
                                                                </div>
                                                            );
                                                        })}
                                                    </div>
                                                ) : fs.average !== undefined ? (
                                                    <>
                                                        <strong>{fs.average}</strong>
                                                        <span>{t(`평균 (${fs.count}건)`, `Avg (${fs.count} entries)`)}</span>
                                                    </>
                                                ) : (
                                                    <div className="form-opt-bars" style={{display: "flex", flexDirection: "column", gap: 5, marginTop: 4}}>
                                                        {Object.entries(fs.optionCounts ?? {}).map(([opt, cnt]) => {
                                                            const pct = Math.round((cnt / maxOptCount) * 100);
                                                            return (
                                                                <div key={opt} style={{display: "flex", flexDirection: "column", gap: 2}}>
                                                                    <div className="form-opt-bar-row">
                                                                        <span>{opt}</span>
                                                                        <strong>{cnt}</strong>
                                                                    </div>
                                                                    <div style={{height: 5, borderRadius: 3, background: "#f4f4f5", overflow: "hidden"}}>
                                                                        <div style={{width: `${pct}%`, height: "100%", background: "#18181b"}} />
                                                                    </div>
                                                                </div>
                                                            );
                                                        })}
                                                    </div>
                                                )}
                                            </div>
                                        );
                                    })}
                            </section>

                            <section className="form-card" style={{padding: 0, overflow: "hidden"}}>
                                <div className="form-table-head-bar">
                                    <strong>{t("수집된 응답 목록", "Collected Responses")}</strong>
                                    <div style={{display: "flex", alignItems: "center", gap: 8}}>
                                        <button
                                            type="button"
                                            className="form-open-sheet-btn"
                                            disabled={responses.length === 0}
                                            onClick={handleExportCsv}
                                        >
                                            <Download size={12} />
                                            <span>{t("CSV 내보내기", "Export CSV")}</span>
                                        </button>
                                        <button
                                            type="button"
                                            className="form-open-sheet-btn"
                                            onClick={() => handleOpenTarget(spec.targetSheetId)}
                                        >
                                            {isTargetDb
                                                ? t("Database에서 표·칸반 분석", "Analyze in Database")
                                                : t("Sheets에서 수식·칸반 분석", "Analyze in Sheets")}{" "}
                                            <ArrowUpRight size={12} />
                                        </button>
                                    </div>
                                </div>
                                {responses.length === 0 ? (
                                    <div style={{padding: 28, textAlign: "center", fontSize: 13, color: "#71717a"}}>
                                        {t("아직 제출된 응답이 없습니다. '응답 제출 미리보기' 탭에서 첫 응답을 제출해 보세요.", "No responses yet. Submit one in the Live Preview tab.")}
                                    </div>
                                ) : (
                                    <div style={{overflowX: "auto"}}>
                                        <table className="site-compare-table">
                                            <thead>
                                                <tr>
                                                    <th>#</th>
                                                    <th>{t("제출 시각", "Timestamp")}</th>
                                                    {spec.fields.map(f => (
                                                        <th key={f.id}>{f.label}</th>
                                                    ))}
                                                </tr>
                                            </thead>
                                            <tbody>
                                                {responses.map(r => (
                                                    <tr key={r.rowIndex}>
                                                        <td>{r.rowIndex}</td>
                                                        <td><code>{r.timestamp}</code></td>
                                                        {spec.fields.map(f => (
                                                            <td key={f.id}>
                                                                {r.answers[f.id] === null || r.answers[f.id] === undefined
                                                                    ? "—"
                                                                    : String(r.answers[f.id])}
                                                            </td>
                                                        ))}
                                                    </tr>
                                                ))}
                                            </tbody>
                                        </table>
                                    </div>
                                )}
                            </section>
                        </>
                    )}
                </div>
            </div>
        </div>
    );
}
