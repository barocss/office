import {useMemo, useState} from "react";
import {
    ArrowDown,
    ArrowUp,
    ArrowUpRight,
    BarChart3,
    CheckCircle2,
    Copy,
    Eye,
    FileSpreadsheet,
    Plus,
    Send,
    SlidersHorizontal,
    Star,
    Trash2,
} from "lucide-react";
import type {DocUnit, Workspace} from "@barocss/office-core";
import {createOffice} from "@barocss/office-sdk";
import type {FormField, FormFieldType} from "@barocss/office-sdk";
import {useLocale} from "../lib/i18n.ts";

interface FormStageProps {
    workspace: Workspace;
    unit: DocUnit;
    onOpenSheet: (sheetUnitId: string) => void;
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

export default function FormStage({workspace, unit, onOpenSheet, onMutated}: FormStageProps) {
    const {locale, t} = useLocale();
    const [mode, setMode] = useState<FormMode>("builder");
    const [rev, setRev] = useState(0);
    const [answers, setAnswers] = useState<Record<string, string | number | boolean>>({});
    const [submitErr, setSubmitErr] = useState("");
    const [lastSubmit, setLastSubmit] = useState<{rowIndex: number; targetSheetId: string; syncedBindings: number} | null>(null);

    const form = useMemo(() => createOffice(workspace).form(unit.id), [workspace, unit.id, rev]);
    const spec = useMemo(() => form.getSpec(), [form, rev]);
    const responses = useMemo(() => form.listResponses(), [form, rev]);
    const summary = useMemo(() => form.getSummary(), [form, rev]);
    const sheetUnits = useMemo(() => workspace.listUnits().filter(u => u.kind === "sheet"), [workspace, rev]);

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
        form.ensureTargetSheet();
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

    return (
        <div className="form-stage-root">
            {/* Sub-header Mode Bar */}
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
                        <span>{t(`응답 요약 (${responses.length})`, `Responses (${responses.length})`)}</span>
                    </button>
                </div>

                <div className="form-bar-right">
                    <label className="form-target-sheet-select">
                        <FileSpreadsheet size={13} color="#52525b" />
                        <span>{t("적재 시트:", "Target Sheet:")}</span>
                        <select
                            value={spec.targetSheetId}
                            onChange={e => {
                                form.setSpec({targetSheetId: e.target.value});
                                form.ensureTargetSheet();
                                refresh();
                            }}
                        >
                            {!sheetUnits.some(s => s.id === spec.targetSheetId) && (
                                <option value={spec.targetSheetId}>{spec.targetSheetId}</option>
                            )}
                            {sheetUnits.map(s => (
                                <option key={s.id} value={s.id}>
                                    {s.title} ({s.id})
                                </option>
                            ))}
                        </select>
                    </label>
                    <button
                        type="button"
                        className="form-open-sheet-btn"
                        onClick={() => {
                            form.ensureTargetSheet();
                            onOpenSheet(spec.targetSheetId);
                        }}
                    >
                        <span>{t("연결된 시트 열기", "Open Linked Sheet")}</span>
                        <ArrowUpRight size={13} />
                    </button>
                </div>
            </div>

            {/* Main Centered Canvas */}
            <div className="form-stage-scroll">
                <div className="form-stage-container">
                    {mode === "builder" && (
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
                                {spec.fields.map((field: FormField, idx: number) => (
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
                                            <input
                                                className="form-field-sub-input"
                                                value={field.placeholder ?? ""}
                                                onChange={e => {
                                                    form.updateField(field.id, {placeholder: e.target.value});
                                                    refresh();
                                                }}
                                                placeholder={t("입력 안내 문구 (placeholder)...", "Placeholder text...")}
                                            />
                                        )}

                                        <div className="form-field-footer">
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
                                ))}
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
                                            {t(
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
                                    <button
                                        type="button"
                                        className="form-open-sheet-btn"
                                        onClick={() => onOpenSheet(lastSubmit.targetSheetId)}
                                    >
                                        {t("시트 확인", "View Sheet")} <ArrowUpRight size={12} />
                                    </button>
                                </div>
                            )}

                            {submitErr && <div className="form-error-banner">{submitErr}</div>}

                            <div className="form-live-fields">
                                {spec.fields.map(field => {
                                    const val = answers[field.id];
                                    return (
                                        <div key={field.id} className="form-live-field">
                                            <label className="form-live-label">
                                                <span>{field.label}</span>
                                                {field.required && <span className="form-req-star">*</span>}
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
                                    {t(`제출 시 ${spec.targetSheetId} 시트에 자동 추가됩니다.`, `Appends directly to sheet: ${spec.targetSheetId}`)}
                                </span>
                                <button type="submit" className="site-btn-primary" style={{display: "inline-flex", alignItems: "center", gap: 6}}>
                                    <Send size={13} />
                                    <span>{spec.submitLabel || t("응답 제출", "Submit")}</span>
                                </button>
                            </div>
                        </form>
                    )}

                    {mode === "responses" && (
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
                                    .map(fs => (
                                        <div key={fs.fieldId} className="form-card form-stat-card">
                                            <span className="form-meta-label">{fs.label}</span>
                                            {fs.average !== undefined ? (
                                                <>
                                                    <strong>{fs.average}</strong>
                                                    <span>{t(`평균 (${fs.count}건)`, `Avg (${fs.count} entries)`)}</span>
                                                </>
                                            ) : (
                                                <div className="form-opt-bars">
                                                    {Object.entries(fs.optionCounts ?? {}).map(([opt, cnt]) => (
                                                        <div key={opt} className="form-opt-bar-row">
                                                            <span>{opt}</span>
                                                            <strong>{cnt}</strong>
                                                        </div>
                                                    ))}
                                                </div>
                                            )}
                                        </div>
                                    ))}
                            </section>

                            <section className="form-card" style={{padding: 0, overflow: "hidden"}}>
                                <div className="form-table-head-bar">
                                    <strong>{t("수집된 응답 목록", "Collected Responses")}</strong>
                                    <button
                                        type="button"
                                        className="form-open-sheet-btn"
                                        onClick={() => onOpenSheet(spec.targetSheetId)}
                                    >
                                        {t("Sheets에서 수식·칸반 분석", "Analyze in Sheets")} <ArrowUpRight size={12} />
                                    </button>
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
