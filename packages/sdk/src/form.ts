import type {NodeJSON} from "@barocss/doc-sync";
import {DocUnit, SheetUnit, Workspace} from "@barocss/office-core";
import {formSpecToSchemaNodes} from "@barocss/office-schemas";
import {getAutomationEngine} from "./automations.js";
import type {AutomationRunLog} from "./automations.js";
import {syncCrossUnitBindings} from "./binding.js";
import {DatabaseFacade} from "./database.js";
import type {DatabaseColumn, DatabaseColumnType} from "./database.js";

export type FormFieldType = "text" | "textarea" | "number" | "select" | "checkbox" | "date" | "rating" | "page_break";
export type FormConditionOp = "equals" | "not_equals" | "lte" | "gte" | "contains";

export const PAGE_BREAK_SENTINEL = "__BAROCSS_PAGE_BREAK__";

export interface FormTemplate {
    id: string;
    nameKo: string;
    nameEn: string;
    spec: Partial<FormSpec>;
}

export interface FormField {
    id: string;
    label: string;
    type: FormFieldType;
    required?: boolean;
    placeholder?: string;
    options?: string[];
    /** Optional regex pattern validated on submission (v1.4.0). */
    pattern?: string;
    /** Optional default value pre-populated in fill view (v1.4.0). */
    defaultValue?: string;
    /** Optional conditional visibility rule referencing an earlier field's id (v1.4.0). */
    conditionFieldId?: string;
    conditionOp?: FormConditionOp;
    conditionValue?: string;
}

export interface FormSpec {
    version: 1 | 2;
    title: string;
    description: string;
    targetSheetId: string;
    /** Optional target Database unit id (v1.6.0). Persisted cleanly via targetSheetId when kind==="database" or id starts with "db-". */
    targetDatabaseId?: string;
    submitLabel: string;
    fields: FormField[];
}

export interface FormResponseEntry {
    rowIndex: number;
    timestamp: string;
    answers: Record<string, string | number | boolean | null>;
}

export interface FormSubmitResult {
    rowIndex: number;
    targetSheetId: string;
    targetDatabaseId?: string;
    recordId?: string;
    timestamp: string;
    syncedBindings: number;
}

export interface FormFieldStat {
    fieldId: string;
    label: string;
    type: FormFieldType;
    count: number;
    average?: number;
    sum?: number;
    optionCounts?: Record<string, number>;
    ratingDistribution?: Record<string, number>;
}

export interface FormSummaryReport {
    formUnitId: string;
    targetSheetId: string;
    totalResponses: number;
    fieldStats: FormFieldStat[];
}

export const FORM_SPEC_PREFIX = "BAROCSS_FORM_V1:";

export const FORM_TEMPLATES: Array<{id: string; nameKo: string; nameEn: string; spec: Partial<FormSpec>}> = [
    {
        id: "nps",
        nameKo: "NPS 고객 만족도 조사",
        nameEn: "NPS Customer Satisfaction",
        spec: {
            title: "NPS 고객 만족도 조사",
            description: "서비스 이용 경험을 2단계로 간단히 평가해 주세요. 응답은 연결된 시트/DB에 즉시 집계됩니다.",
            submitLabel: "만족도 제출",
            fields: [
                {id: "f-nps-org", label: "이름 / 회사명", type: "text", required: true, placeholder: "홍길동 (BaroCSS)"},
                {
                    id: "f-nps-plan",
                    label: "이용 중인 플랜",
                    type: "select",
                    required: true,
                    options: ["스타터", "프로", "엔터프라이즈"],
                },
                {id: "f-nps-score", label: "주변에 추천할 의향 (1-5)", type: "rating", required: true},
                {
                    id: "pb-nps-detail",
                    label: "상세 피드백",
                    type: "page_break",
                    placeholder: "만족했던 점과 개선이 필요한 부분을 알려주세요.",
                },
                {
                    id: "f-nps-improve",
                    label: "가장 아쉬웠던 점 (3점 이하일 때 표시)",
                    type: "textarea",
                    placeholder: "불편하셨던 워크플로우나 기능을 구체적으로 알려주세요.",
                    conditionFieldId: "f-nps-score",
                    conditionOp: "lte",
                    conditionValue: "3",
                },
                {
                    id: "f-nps-best",
                    label: "가장 유용했던 기능",
                    type: "textarea",
                    placeholder: "팀에서 가장 자주 사용하는 기능을 적어주세요.",
                },
                {id: "f-nps-interview", label: "제품팀 15분 인터뷰 참여 가능", type: "checkbox"},
            ],
        },
    },
    {
        id: "bug",
        nameKo: "버그 리포트 / 이슈 접수",
        nameEn: "Bug Report / Issue Intake",
        spec: {
            title: "버그 리포트 / 이슈 접수",
            description: "발견된 문제의 재현 절차와 심각도를 남겨주시면 담당 엔지니어에게 자동 분류됩니다.",
            submitLabel: "이슈 등록",
            fields: [
                {
                    id: "f-bug-title",
                    label: "이슈 제목",
                    type: "text",
                    required: true,
                    placeholder: "예: 시트 필터 적용 후 셀 복사가 동작하지 않음",
                },
                {
                    id: "f-bug-severity",
                    label: "심각도",
                    type: "select",
                    required: true,
                    options: ["긴급 (P0)", "높음 (P1)", "보통 (P2)", "낮음 (P3)"],
                },
                {
                    id: "f-bug-area",
                    label: "발생 영역",
                    type: "select",
                    required: true,
                    options: ["Docs", "Sheets", "Slides", "Forms", "Database", "AI / MCP"],
                },
                {
                    id: "f-bug-steps",
                    label: "재현 절차 및 기대 동작",
                    type: "textarea",
                    required: true,
                    placeholder: "1. ...\n2. ...\n3. 기대 결과 vs 실제 결과",
                },
                {
                    id: "f-bug-email",
                    label: "제보자 이메일",
                    type: "text",
                    placeholder: "engineer@company.com",
                    pattern: "^[^@\\s]+@[^@\\s]+\\.[^@\\s]+$",
                },
            ],
        },
    },
    {
        id: "hiring",
        nameKo: "채용 지원서",
        nameEn: "Job Application",
        spec: {
            title: "채용 지원서",
            description: "기본 정보와 포트폴리오를 2단계로 작성해 주세요. 제출된 지원서는 채용 트래커에 바로 기록됩니다.",
            submitLabel: "지원서 제출",
            fields: [
                {id: "f-hire-name", label: "성명", type: "text", required: true, placeholder: "김서연"},
                {
                    id: "f-hire-email",
                    label: "이메일",
                    type: "text",
                    required: true,
                    placeholder: "applicant@example.com",
                    pattern: "^[^@\\s]+@[^@\\s]+\\.[^@\\s]+$",
                },
                {
                    id: "f-hire-role",
                    label: "지원 포지션",
                    type: "select",
                    required: true,
                    options: ["Frontend Engineer", "Systems / CRDT Engineer", "Product Designer", "AI Research Engineer"],
                },
                {id: "f-hire-years", label: "관련 경력 (년)", type: "number", required: true, placeholder: "3"},
                {
                    id: "pb-hire-portfolio",
                    label: "포트폴리오 & 합류 일정",
                    type: "page_break",
                    placeholder: "대표 프로젝트 링크와 지원 동기를 공유해 주세요.",
                },
                {
                    id: "f-hire-portfolio",
                    label: "GitHub / 포트폴리오 URL",
                    type: "text",
                    required: true,
                    placeholder: "https://github.com/username",
                },
                {id: "f-hire-start", label: "합류 가능일", type: "date"},
                {
                    id: "f-hire-motivation",
                    label: "지원 동기 및 대표 성과",
                    type: "textarea",
                    required: true,
                    placeholder: "가장 자신 있는 프로젝트와 본인의 기여를 간략히 작성해 주세요.",
                },
                {id: "f-hire-consent", label: "채용 심사 목적의 개인정보 수집에 동의합니다", type: "checkbox", required: true},
            ],
        },
    },
    {
        id: "rsvp",
        nameKo: "이벤트 / 웨비나 RSVP",
        nameEn: "Event / Webinar RSVP",
        spec: {
            title: "이벤트 / 웨비나 참석 신청 (RSVP)",
            description: "참석 형태와 사전 질문을 남겨주시면 행사 안내 및 접속 링크를 보내드립니다.",
            submitLabel: "참석 확정",
            fields: [
                {id: "f-rsvp-name", label: "참석자 성함", type: "text", required: true, placeholder: "박민수"},
                {
                    id: "f-rsvp-email",
                    label: "이메일",
                    type: "text",
                    required: true,
                    placeholder: "attendee@company.com",
                    pattern: "^[^@\\s]+@[^@\\s]+\\.[^@\\s]+$",
                },
                {
                    id: "f-rsvp-mode",
                    label: "참석 형태",
                    type: "select",
                    required: true,
                    options: ["오프라인 현장 참석", "온라인 라이브 시청", "녹화본만 요청"],
                },
                {id: "f-rsvp-guests", label: "동반 참석 인원", type: "number", placeholder: "0"},
                {
                    id: "f-rsvp-question",
                    label: "사전 질문 / 관심 주제",
                    type: "textarea",
                    placeholder: "Q&A 세션에서 다뤄줬으면 하는 질문이 있다면 적어주세요.",
                },
                {id: "f-rsvp-reminder", label: "행사 시작 1시간 전 리마인더 수신 동의", type: "checkbox"},
            ],
        },
    },
];

function isPageBreakSentinel(placeholder: unknown): placeholder is string {
    return (
        typeof placeholder === "string" &&
        (placeholder === PAGE_BREAK_SENTINEL || placeholder.startsWith(`${PAGE_BREAK_SENTINEL}:`))
    );
}

function decodePageBreakSubtitle(placeholder: string): string | undefined {
    if (!placeholder.startsWith(`${PAGE_BREAK_SENTINEL}:`)) return undefined;
    const subtitle = placeholder.slice(PAGE_BREAK_SENTINEL.length + 1);
    return subtitle || undefined;
}

function encodeFieldForSchema(f: FormField): FormField & {type: Exclude<FormFieldType, "page_break">} {
    if (f.type === "page_break") {
        const subtitle = f.placeholder?.trim();
        return {
            ...f,
            type: "text",
            required: false,
            placeholder: subtitle ? `${PAGE_BREAK_SENTINEL}:${subtitle}` : PAGE_BREAK_SENTINEL,
            options: undefined,
            pattern: undefined,
            defaultValue: undefined,
        };
    }
    return f as FormField & {type: Exclude<FormFieldType, "page_break">};
}

function normalizeFormField(f: FormField): FormField {
    if (f.type === "page_break") {
        const subtitle = isPageBreakSentinel(f.placeholder) ? decodePageBreakSubtitle(f.placeholder) : f.placeholder;
        return {
            ...f,
            type: "page_break",
            required: false,
            ...(subtitle ? {placeholder: subtitle} : {placeholder: undefined}),
        };
    }
    if (isPageBreakSentinel(f.placeholder)) {
        const subtitle = decodePageBreakSubtitle(f.placeholder);
        return {
            ...f,
            type: "page_break",
            required: false,
            ...(subtitle ? {placeholder: subtitle} : {placeholder: undefined}),
        };
    }
    return f;
}

function dataFields(fields: FormField[]): FormField[] {
    return fields.filter(f => f.type !== "page_break");
}

/**
 * Evaluates whether a FormField should be visible given the current answers map.
 */
export function isFieldVisible(
    field: Pick<FormField, "conditionFieldId" | "conditionOp" | "conditionValue">,
    answers: Record<string, string | number | boolean | null | undefined>,
): boolean {
    const depId = field.conditionFieldId?.trim();
    if (!depId) return true;
    const raw = answers[depId];
    const target = field.conditionValue ?? "";
    const op = field.conditionOp ?? "equals";

    if (op === "lte" || op === "gte") {
        const leftNum = Number(raw);
        const rightNum = Number(target);
        if (!Number.isFinite(leftNum) || !Number.isFinite(rightNum) || raw === "" || raw === null || raw === undefined) {
            return false;
        }
        return op === "lte" ? leftNum <= rightNum : leftNum >= rightNum;
    }

    const leftStr = raw === null || raw === undefined ? "" : String(raw).trim();
    const rightStr = String(target).trim();
    if (op === "equals") return leftStr === rightStr;
    if (op === "not_equals") return leftStr !== "" && leftStr !== rightStr;
    if (op === "contains") return leftStr.toLowerCase().includes(rightStr.toLowerCase());
    return true;
}

function defaultFormSpec(unitId: string, title?: string): FormSpec {
    return {
        version: 2,
        title: title || "새 입력 폼",
        description: "제출된 응답은 연결된 시트에 실시간으로 자동 기록됩니다.",
        targetSheetId: `sheet-${unitId.replace(/^form-/, "")}-responses`,
        submitLabel: "응답 제출",
        fields: [
            {id: "f-name", label: "이름 / 회사", type: "text", required: true, placeholder: "홍길동 (BaroCSS)"},
            {id: "f-category", label: "구분", type: "select", required: true, options: ["제품 피드백", "도입 문의", "기술 지원"]},
            {id: "f-rating", label: "만족도 (1-5)", type: "rating", required: true},
            {
                id: "f-followup",
                label: "개선이 필요한 부분 (3점 이하일 때 표시)",
                type: "textarea",
                placeholder: "불편하셨던 점을 알려주시면 우선 개선하겠습니다.",
                conditionFieldId: "f-rating",
                conditionOp: "lte",
                conditionValue: "3",
            },
            {id: "f-notes", label: "상세 내용", type: "textarea", placeholder: "의견을 자유롭게 남겨주세요."},
        ],
    };
}

function readRawDocText(unit: DocUnit): string {
    const children = unit.readModel().children ?? [];
    const lines: string[] = [];
    for (const block of children) {
        const runs = (block as {runs?: Array<{text?: string}>}).runs ?? [];
        const line = runs.map(r => r.text ?? "").join("");
        if (line) lines.push(line);
    }
    return lines.join("\n").trim();
}

function writeRawDocText(unit: DocUnit, text: string): void {
    const current = unit.readModel().children ?? [];
    const ops: Array<
        | {op: "insert"; at: [number]; content: Array<{type: "paragraph"; runs: Array<{text: string; marks: Record<string, never>}>}>}
        | {op: "delete"; at: [number]; count: number}
    > = [
        {
            op: "insert",
            at: [0],
            content: [{type: "paragraph", runs: [{text, marks: {}}]}],
        },
    ];
    if (current.length > 0) {
        ops.push({op: "delete", at: [1], count: current.length});
    }
    unit.client.edit(ops as never);
}

function parseFormFieldNode(node: NodeJSON, idx: number): FormField {
    const a = (node.attrs ?? {}) as Record<string, unknown>;
    const rawPlaceholder = typeof a.placeholder === "string" ? a.placeholder : "";
    const isPageBreak = isPageBreakSentinel(rawPlaceholder);
    const decodedPlaceholder = isPageBreak ? decodePageBreakSubtitle(rawPlaceholder) : rawPlaceholder || undefined;

    let options: string[] | undefined;
    if (!isPageBreak && typeof a.optionsJson === "string" && a.optionsJson) {
        try {
            const parsed = JSON.parse(a.optionsJson);
            if (Array.isArray(parsed) && parsed.length > 0) options = parsed.map(String);
        } catch {
            options = undefined;
        }
    }
    const conditionFieldId = typeof a.conditionFieldId === "string" && a.conditionFieldId ? a.conditionFieldId : undefined;
    return {
        id: typeof a.fieldId === "string" && a.fieldId ? a.fieldId : `f-${idx + 1}`,
        label: typeof a.label === "string" && a.label ? a.label : isPageBreak ? `페이지 ${idx + 1}` : `질문 ${idx + 1}`,
        type: isPageBreak ? "page_break" : ((typeof a.fieldType === "string" ? a.fieldType : "text") as FormFieldType),
        required: isPageBreak ? false : a.required === true,
        ...(decodedPlaceholder ? {placeholder: decodedPlaceholder} : {}),
        ...(options ? {options} : {}),
        ...(!isPageBreak && typeof a.pattern === "string" && a.pattern ? {pattern: a.pattern} : {}),
        ...(!isPageBreak && typeof a.defaultValue === "string" && a.defaultValue ? {defaultValue: a.defaultValue} : {}),
        ...(conditionFieldId
            ? {
                  conditionFieldId,
                  conditionOp: (typeof a.conditionOp === "string" ? a.conditionOp : "equals") as FormConditionOp,
                  conditionValue: typeof a.conditionValue === "string" ? a.conditionValue : "",
              }
            : {}),
    };
}

function formFieldToNode(f: FormField): NodeJSON {
    const encoded = encodeFieldForSchema(f);
    return {
        type: "form-field",
        attrs: {
            fieldId: encoded.id,
            label: encoded.label,
            fieldType: encoded.type,
            required: Boolean(encoded.required),
            placeholder: encoded.placeholder ?? "",
            optionsJson: JSON.stringify(encoded.options ?? []),
            pattern: encoded.pattern ?? "",
            defaultValue: encoded.defaultValue ?? "",
            conditionFieldId: encoded.conditionFieldId ?? "",
            conditionOp: encoded.conditionOp ?? "equals",
            conditionValue: encoded.conditionValue ?? "",
        },
    };
}

function mapFormFieldTypeToDbColType(type: FormFieldType): DatabaseColumnType {
    if (type === "number") return "number";
    if (type === "select") return "select";
    if (type === "checkbox") return "checkbox";
    if (type === "date") return "date";
    if (type === "rating") return "rating";
    return "text";
}

function findMatchingDbColumn(
    fields: FormField[],
    field: FormField,
    columns: DatabaseColumn[],
    usedColIds: Set<string>,
): DatabaseColumn | undefined {
    const formColId = `col-form-${field.id}`;
    const byId = columns.find(c => !usedColIds.has(c.id) && (c.id === field.id || c.id === formColId));
    if (byId) return byId;

    const normalizedLabel = field.label.trim().toLowerCase();
    const byLabel = columns.find(c => !usedColIds.has(c.id) && c.name.trim().toLowerCase() === normalizedLabel);
    if (byLabel) return byLabel;

    const firstTextField = fields.find(f => f.type === "text" || f.type === "textarea");
    if (firstTextField && firstTextField.id === field.id) {
        const titleCol =
            columns.find(c => !usedColIds.has(c.id) && c.id === "c-title") ??
            columns.find(c => !usedColIds.has(c.id) && c.type === "text");
        if (titleCol) return titleCol;
    }

    return undefined;
}

function coerceFormAnswer(field: FormField, raw: unknown): string | number | boolean | null {
    if (raw === undefined || raw === null || raw === "") {
        return field.type === "checkbox" ? false : null;
    }
    if (field.type === "number" || field.type === "rating") {
        const n = Number(raw);
        return Number.isFinite(n) ? n : String(raw);
    }
    if (field.type === "checkbox") {
        return Boolean(raw);
    }
    return String(raw);
}

function writeNativeFormNodes(unit: DocUnit, spec: FormSpec): void {
    const schemaSafeSpec = {
        ...spec,
        fields: spec.fields.map(encodeFieldForSchema),
    };
    const nodes = formSpecToSchemaNodes(schemaSafeSpec, spec.title);
    const currentLen = unit.readModel().children?.length ?? 0;
    const ops: Array<{op: "insert"; at: [number]; content: NodeJSON[]} | {op: "delete"; at: [number]; count: number}> = [
        {op: "insert", at: [0], content: nodes},
    ];
    if (currentLen > 0) {
        ops.push({op: "delete", at: [nodes.length], count: currentLen});
    }
    unit.client.edit(ops as never);
}

/**
 * High-level semantic Facade for BaroCSS Office Forms.
 * - On native `kind: "form"` units (`OFFICE_FORM_SCHEMA`, v1.4.0): stores `form-header` and
 *   individual `form-field` CRDT nodes so concurrent humans/agents can edit separate questions safely.
 * - On legacy `kind: "doc"` units: seamlessly reads/writes `BAROCSS_FORM_V1:` JSON for backwards compatibility.
 */
export class FormFacade {
    static readonly templates: FormTemplate[] = FORM_TEMPLATES;
    readonly workspace: Workspace;
    readonly unit: DocUnit;

    constructor(workspace: Workspace, unit: DocUnit) {
        this.workspace = workspace;
        this.unit = unit;
    }

    get id(): string {
        return this.unit.id;
    }

    get isNativeFormSchema(): boolean {
        return this.unit.kind === "form";
    }

    private isDatabaseTargetId(targetId: string | undefined): boolean {
        const trimmed = targetId?.trim();
        if (!trimmed) return false;
        const meta = this.workspace.getUnitMeta(trimmed);
        if (meta) return meta.kind === "database";
        return trimmed.startsWith("db-");
    }

    getTargetKind(): "sheet" | "database" {
        const spec = this.getSpec();
        return this.isDatabaseTargetId(spec.targetDatabaseId || spec.targetSheetId) ? "database" : "sheet";
    }

    getSpec(): FormSpec {
        const meta = this.workspace.getUnitMeta(this.unit.id);

        // 1. Native OFFICE_FORM_SCHEMA (`kind === "form"`)
        if (this.isNativeFormSchema) {
            const children = this.unit.readModel().children ?? [];
            const headerNode = children.find(c => c.type === "form-header");
            const fieldNodes = children.filter(c => c.type === "form-field");
            const hasExplicitTarget =
                typeof headerNode?.attrs?.targetSheetId === "string" && headerNode.attrs.targetSheetId.trim().length > 0;
            if (headerNode && (fieldNodes.length > 0 || hasExplicitTarget)) {
                const a = (headerNode.attrs ?? {}) as Record<string, unknown>;
                const title = typeof a.title === "string" && a.title ? a.title : meta?.title ?? "새 입력 폼";
                const targetSheetId =
                    typeof a.targetSheetId === "string" && a.targetSheetId.trim()
                        ? a.targetSheetId.trim()
                        : `sheet-${this.unit.id.replace(/^form-/, "")}-responses`;
                const isDb = this.isDatabaseTargetId(targetSheetId);
                return {
                    version: 2,
                    title,
                    description: typeof a.description === "string" ? a.description : "",
                    targetSheetId,
                    ...(isDb ? {targetDatabaseId: targetSheetId} : {}),
                    submitLabel: typeof a.submitLabel === "string" && a.submitLabel ? a.submitLabel : "응답 제출",
                    fields: fieldNodes.map((n, idx) => parseFormFieldNode(n, idx)),
                };
            }
            return defaultFormSpec(this.unit.id, meta?.title);
        }

        // 2. Legacy DocUnit JSON storage (`BAROCSS_FORM_V1:`)
        const raw = readRawDocText(this.unit);
        if (raw.startsWith(FORM_SPEC_PREFIX)) {
            try {
                const parsed = JSON.parse(raw.slice(FORM_SPEC_PREFIX.length)) as Partial<FormSpec>;
                if (parsed && Array.isArray(parsed.fields)) {
                    const explicitDb =
                        typeof parsed.targetDatabaseId === "string" && parsed.targetDatabaseId.trim()
                            ? parsed.targetDatabaseId.trim()
                            : undefined;
                    const targetSheetId =
                        explicitDb ??
                        (typeof parsed.targetSheetId === "string" && parsed.targetSheetId.trim()
                            ? parsed.targetSheetId.trim()
                            : `sheet-${this.unit.id.replace(/^form-/, "")}-responses`);
                    const isDb = Boolean(explicitDb) || this.isDatabaseTargetId(targetSheetId);
                    return {
                        version: 1,
                        title: typeof parsed.title === "string" ? parsed.title : meta?.title ?? "새 입력 폼",
                        description: typeof parsed.description === "string" ? parsed.description : "",
                        targetSheetId,
                        ...(isDb ? {targetDatabaseId: explicitDb ?? targetSheetId} : {}),
                        submitLabel: typeof parsed.submitLabel === "string" && parsed.submitLabel ? parsed.submitLabel : "응답 제출",
                        fields: parsed.fields.map(normalizeFormField),
                    };
                }
            } catch {
                // Fall back to default spec
            }
        }
        return defaultFormSpec(this.unit.id, meta?.title);
    }

    listTemplates(): FormTemplate[] {
        return FORM_TEMPLATES;
    }

    applyTemplate(templateId: string): FormSpec {
        const template = FORM_TEMPLATES.find(t => t.id === templateId);
        if (!template) {
            throw new Error(`Unknown form template: ${templateId}`);
        }
        const patch: Partial<Omit<FormSpec, "version">> = {
            ...(template.spec.title !== undefined ? {title: template.spec.title} : {}),
            ...(template.spec.description !== undefined ? {description: template.spec.description} : {}),
            ...(template.spec.submitLabel !== undefined ? {submitLabel: template.spec.submitLabel} : {}),
            ...(template.spec.fields !== undefined
                ? {
                      fields: template.spec.fields.map(f => ({
                          ...f,
                          ...(f.options ? {options: [...f.options]} : {}),
                      })),
                  }
                : {}),
        };
        return this.setSpec(patch);
    }

    setSpec(patch: Partial<Omit<FormSpec, "version">>): FormSpec {
        const current = this.getSpec();
        let nextTarget = current.targetSheetId;
        if (patch.targetDatabaseId !== undefined && patch.targetDatabaseId.trim()) {
            nextTarget = patch.targetDatabaseId.trim();
        } else if (patch.targetSheetId !== undefined && patch.targetSheetId.trim()) {
            nextTarget = patch.targetSheetId.trim();
        }
        const nextIsDb =
            patch.targetDatabaseId !== undefined
                ? Boolean(patch.targetDatabaseId.trim())
                : this.isDatabaseTargetId(nextTarget);
        const next: FormSpec = {
            version: this.isNativeFormSchema ? 2 : 1,
            title: patch.title !== undefined ? patch.title : current.title,
            description: patch.description !== undefined ? patch.description : current.description,
            targetSheetId: nextTarget,
            ...(nextIsDb ? {targetDatabaseId: nextTarget} : {}),
            submitLabel: patch.submitLabel !== undefined ? patch.submitLabel : current.submitLabel,
            fields: patch.fields !== undefined ? patch.fields.map(normalizeFormField) : current.fields,
        };
        if (this.isNativeFormSchema) {
            writeNativeFormNodes(this.unit, next);
        } else {
            writeRawDocText(this.unit, `${FORM_SPEC_PREFIX}${JSON.stringify(next)}`);
        }
        if (patch.title && this.workspace.getUnitMeta(this.unit.id)) {
            this.workspace.renameUnit(this.unit.id, patch.title);
        }
        return next;
    }

    addField(field: Omit<FormField, "id"> & {id?: string}): FormField {
        const spec = this.getSpec();
        const isPageBreak = field.type === "page_break";
        const id =
            field.id ||
            `${isPageBreak ? "pb" : "f"}-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 5)}`;
        const created: FormField = {
            id,
            label: field.label,
            type: field.type,
            required: isPageBreak ? false : field.required ?? false,
            placeholder: field.placeholder,
            options: field.type === "select" ? (field.options?.length ? field.options : ["옵션 1", "옵션 2"]) : undefined,
            pattern: isPageBreak ? undefined : field.pattern,
            defaultValue: isPageBreak ? undefined : field.defaultValue,
            conditionFieldId: field.conditionFieldId,
            conditionOp: field.conditionOp,
            conditionValue: field.conditionValue,
        };
        if (this.isNativeFormSchema) {
            const children = this.unit.readModel().children ?? [];
            const hasHeader = children.some(c => c.type === "form-header");
            const hasFields = children.some(c => c.type === "form-field");
            if (hasHeader && hasFields) {
                // Field-level CRDT append (does not overwrite sibling fields edited concurrently)
                this.unit.client.edit([{op: "insert", at: [children.length], content: [formFieldToNode(created)]}] as never);
                return created;
            }
        }
        this.setSpec({fields: [...spec.fields, created]});
        return created;
    }

    updateField(fieldId: string, patch: Partial<Omit<FormField, "id">>): FormSpec {
        const spec = this.getSpec();
        if (this.isNativeFormSchema) {
            const children = this.unit.readModel().children ?? [];
            const idx = children.findIndex(c => c.type === "form-field" && c.attrs?.fieldId === fieldId);
            if (idx >= 0) {
                const existing = parseFormFieldNode(children[idx], idx);
                const merged: FormField = {...existing, ...patch, id: fieldId};
                const attrs = formFieldToNode(merged).attrs ?? {};
                this.unit.client.edit([{op: "update", at: [idx], attrs}] as never);
                return this.getSpec();
            }
        }
        return this.setSpec({
            fields: spec.fields.map(f => (f.id === fieldId ? {...f, ...patch} : f)),
        });
    }

    removeField(fieldId: string): FormSpec {
        const spec = this.getSpec();
        if (this.isNativeFormSchema) {
            const children = this.unit.readModel().children ?? [];
            const idx = children.findIndex(c => c.type === "form-field" && c.attrs?.fieldId === fieldId);
            const fieldCount = children.filter(c => c.type === "form-field").length;
            if (idx >= 0 && fieldCount > 1) {
                const depUpdates: Array<{op: "update"; at: [number]; attrs: Record<string, unknown>}> = [];
                for (let i = 0; i < children.length; i++) {
                    if (i === idx || children[i].type !== "form-field") continue;
                    if (children[i].attrs?.conditionFieldId === fieldId) {
                        depUpdates.push({
                            op: "update",
                            at: [i],
                            attrs: {conditionFieldId: "", conditionOp: "equals", conditionValue: ""},
                        });
                    }
                }
                if (depUpdates.length > 0) {
                    this.unit.client.edit(depUpdates as never);
                }
                this.unit.client.edit([{op: "delete", at: [idx], count: 1}] as never);
                return this.getSpec();
            }
        }
        const cleaned = spec.fields
            .filter(f => f.id !== fieldId)
            .map(f => {
                if (f.conditionFieldId !== fieldId) return f;
                const copy = {...f};
                delete copy.conditionFieldId;
                delete copy.conditionOp;
                delete copy.conditionValue;
                return copy;
            });
        return this.setSpec({fields: cleaned});
    }

    moveField(fromIndex: number, toIndex: number): FormSpec {
        const spec = this.getSpec();
        if (fromIndex < 0 || fromIndex >= spec.fields.length || toIndex < 0 || toIndex >= spec.fields.length) {
            return spec;
        }
        const next = [...spec.fields];
        const [item] = next.splice(fromIndex, 1);
        next.splice(toIndex, 0, item);
        return this.setSpec({fields: next});
    }

    ensureTargetSheet(): SheetUnit {
        const spec = this.getSpec();
        const answerFields = dataFields(spec.fields);
        const targetId = spec.targetSheetId;
        let sheet: SheetUnit;
        const existingMeta = this.workspace.getUnitMeta(targetId);
        if (!existingMeta) {
            sheet = this.workspace.createUnit({
                id: targetId,
                kind: "sheet",
                title: `${spec.title} (응답 시트)`,
            }) as SheetUnit;
        } else {
            sheet = this.workspace.requireSheetUnit(targetId);
        }

        sheet.setCell(0, 0, {value: "제출 시각", bold: true, fill: "#f1f5f9"});
        answerFields.forEach((field, idx) => {
            sheet.setCell(0, idx + 1, {
                value: field.label,
                bold: true,
                fill: "#f1f5f9",
                align: field.type === "number" || field.type === "rating" ? "right" : "left",
            });
        });
        return sheet;
    }

    ensureTargetDatabase(): DocUnit {
        const spec = this.getSpec();
        const targetId = spec.targetDatabaseId || spec.targetSheetId;
        const existingMeta = this.workspace.getUnitMeta(targetId);
        let dbUnit: DocUnit;
        if (!existingMeta) {
            dbUnit = this.workspace.createUnit({
                id: targetId,
                kind: "database",
                title: `${spec.title} (응답 DB)`,
            }) as DocUnit;
        } else {
            dbUnit = this.workspace.requireDocUnit(targetId);
        }
        const db = new DatabaseFacade(this.workspace, dbUnit);
        db.ensureInitialized();
        return dbUnit;
    }

    submitResponse(
        answers: Record<string, string | number | boolean | null | undefined>,
        options: {timestamp?: string} = {},
    ): FormSubmitResult {
        const spec = this.getSpec();
        const answerFields = dataFields(spec.fields);
        // Build normalized answers map by field id so conditional checks work consistently
        const byId: Record<string, string | number | boolean | null | undefined> = {};
        for (const field of answerFields) {
            byId[field.id] = answers[field.id] ?? answers[field.label];
        }

        for (const field of answerFields) {
            if (!isFieldVisible(field, byId)) continue;
            const raw = byId[field.id];
            if (
                field.required &&
                (raw === undefined ||
                    raw === null ||
                    String(raw).trim() === "" ||
                    (field.type === "checkbox" && raw === false))
            ) {
                throw new Error(`필수 입력 항목이 비어 있습니다: ${field.label}`);
            }
            if (field.pattern && raw !== undefined && raw !== null && String(raw).trim() !== "") {
                try {
                    const re = new RegExp(field.pattern);
                    if (!re.test(String(raw))) {
                        throw new Error(`형식이 올바르지 않습니다 (${field.label})`);
                    }
                } catch (err) {
                    if (err instanceof Error && err.message.startsWith("형식이 올바르지 않습니다")) throw err;
                }
            }
        }

        const timestamp = options.timestamp ?? new Date().toISOString().slice(0, 16).replace("T", " ");
        const updatedBy = `form:${this.unit.id}`;

        // Route directly to Database unit when target is a Database (v1.6.0)
        const targetId = spec.targetDatabaseId || spec.targetSheetId;
        if (this.isDatabaseTargetId(targetId)) {
            const dbUnit = this.ensureTargetDatabase();
            const db = new DatabaseFacade(this.workspace, dbUnit);
            db.ensureInitialized();
            let dbSpec = db.getSpec();

            const usedColIds = new Set<string>();
            const recordValues: Record<string, unknown> = {};

            for (const field of answerFields) {
                let col = findMatchingDbColumn(answerFields, field, dbSpec.columns, usedColIds);
                if (!col) {
                    col = db.addColumn({
                        id: `col-form-${field.id}`,
                        name: field.label,
                        type: mapFormFieldTypeToDbColType(field.type),
                        options: field.options ? [...field.options] : undefined,
                    });
                    dbSpec = db.getSpec();
                }
                usedColIds.add(col.id);

                if (!isFieldVisible(field, byId)) {
                    recordValues[col.id] = null;
                    continue;
                }
                recordValues[col.id] = coerceFormAnswer(field, byId[field.id]);
            }

            // Default untouched status select column to first stage so Kanban renders cleanly
            const statusCol = dbSpec.columns.find(c => c.id === "c-status" && c.type === "select");
            if (statusCol && !usedColIds.has(statusCol.id) && statusCol.options?.length) {
                recordValues[statusCol.id] = statusCol.options[0];
            }

            const record = db.addRecord(recordValues, {updatedBy});
            const sync = syncCrossUnitBindings(this.workspace);
            return {
                rowIndex: db.getSpec().records.length,
                targetSheetId: targetId,
                targetDatabaseId: targetId,
                recordId: record.id,
                timestamp,
                syncedBindings: sync.updatedCount,
            };
        }

        const sheet = this.ensureTargetSheet();
        const safeRows1 = Math.max(0, sheet.rows - 1);
        const safeCols1 = Math.max(0, Math.min(sheet.columns, answerFields.length + 2));
        const existingEntries =
            safeRows1 > 0 && safeCols1 > 0
                ? sheet.readRange({row: 1, column: 0, rowCount: safeRows1, columnCount: safeCols1, limit: 50_000})
                : [];
        let maxRow = 0;
        for (const entry of existingEntries) {
            if (entry.cell.value !== null && entry.cell.value !== undefined && String(entry.cell.value) !== "") {
                maxRow = Math.max(maxRow, entry.row);
            }
        }
        const targetRow = maxRow + 1;
        const provenance = `Form submission (${spec.title})`;

        sheet.setCell(targetRow, 0, {value: timestamp, updatedBy, provenance});
        answerFields.forEach((field, idx) => {
            if (!isFieldVisible(field, byId)) {
                sheet.setCell(targetRow, idx + 1, {value: null, updatedBy, provenance});
                return;
            }
            const coerced = coerceFormAnswer(field, byId[field.id]);
            sheet.setCell(targetRow, idx + 1, {
                value: coerced,
                align: field.type === "number" || field.type === "rating" ? "right" : field.type === "checkbox" ? "center" : "left",
                updatedBy,
                provenance,
            });
        });

        const sync = syncCrossUnitBindings(this.workspace);
        return {
            rowIndex: targetRow,
            targetSheetId: spec.targetSheetId,
            timestamp,
            syncedBindings: sync.updatedCount,
        };
    }

    async submitResponseAndAutomate(
        answers: Record<string, string | number | boolean | null | undefined>,
        options: {timestamp?: string} = {},
    ): Promise<FormSubmitResult & {automationLogs: AutomationRunLog[]}> {
        const result = this.submitResponse(answers, options);
        const automationLogs = await getAutomationEngine(this.workspace).emit("form.submitted", {
            unitId: this.unit.id,
            answers: {...answers},
            ...answers,
            rowIndex: result.rowIndex,
            recordId: result.recordId,
            targetSheetId: result.targetSheetId,
            targetDatabaseId: result.targetDatabaseId,
            timestamp: result.timestamp,
        });
        return {...result, automationLogs};
    }

    listResponses(): FormResponseEntry[] {
        const spec = this.getSpec();
        const answerFields = dataFields(spec.fields);
        const targetId = spec.targetDatabaseId || spec.targetSheetId;
        if (!this.workspace.getUnitMeta(targetId)) return [];

        if (this.isDatabaseTargetId(targetId)) {
            const dbUnit = this.workspace.requireDocUnit(targetId);
            const dbSpec = new DatabaseFacade(this.workspace, dbUnit).getSpec();
            const fieldToColId = new Map<string, string>();
            const usedColIds = new Set<string>();
            for (const field of answerFields) {
                const col = findMatchingDbColumn(answerFields, field, dbSpec.columns, usedColIds);
                if (col) {
                    usedColIds.add(col.id);
                    fieldToColId.set(field.id, col.id);
                }
            }
            return dbSpec.records.map((rec, idx) => {
                const answers: Record<string, string | number | boolean | null> = {};
                for (const field of answerFields) {
                    const colId = fieldToColId.get(field.id);
                    const raw = colId ? rec.values[colId] : null;
                    if (raw === undefined || raw === null) {
                        answers[field.id] = null;
                    } else if (typeof raw === "string" || typeof raw === "number" || typeof raw === "boolean") {
                        answers[field.id] = raw;
                    } else {
                        answers[field.id] = Array.isArray(raw) ? raw.join(", ") : String(raw);
                    }
                }
                return {
                    rowIndex: idx + 1,
                    timestamp: rec.createdAt ? rec.createdAt.slice(0, 16).replace("T", " ") : "",
                    answers,
                };
            });
        }

        const sheet = this.workspace.requireSheetUnit(spec.targetSheetId);
        const safeRows2 = Math.max(0, sheet.rows - 1);
        const safeCols2 = Math.max(0, Math.min(sheet.columns, answerFields.length + 2));
        const entries =
            safeRows2 > 0 && safeCols2 > 0
                ? sheet.readRange({row: 1, column: 0, rowCount: safeRows2, columnCount: safeCols2, limit: 50_000})
                : [];
        const rows = new Map<number, Map<number, string | number | boolean | null>>();
        for (const entry of entries) {
            const val = entry.cell.value;
            if (val === undefined || val === null || val === "") continue;
            if (!rows.has(entry.row)) rows.set(entry.row, new Map());
            rows.get(entry.row)!.set(entry.column, val as string | number | boolean | null);
        }

        const out: FormResponseEntry[] = [];
        const sortedRows = [...rows.keys()].sort((a, b) => a - b);
        for (const r of sortedRows) {
            const cols = rows.get(r)!;
            const answers: Record<string, string | number | boolean | null> = {};
            answerFields.forEach((field, idx) => {
                answers[field.id] = cols.get(idx + 1) ?? null;
            });
            out.push({
                rowIndex: r,
                timestamp: String(cols.get(0) ?? ""),
                answers,
            });
        }
        return out;
    }

    exportResponsesCsv(): string {
        const spec = this.getSpec();
        const answerFields = dataFields(spec.fields);
        const responses = this.listResponses();
        const escapeCsv = (val: unknown): string => {
            const str = val === null || val === undefined ? "" : String(val);
            return /[",\n\r]/.test(str) ? `"${str.replace(/"/g, '""')}"` : str;
        };
        const header = ["제출 시각", ...answerFields.map(f => f.label)].map(escapeCsv).join(",");
        const lines = responses.map(r =>
            [r.timestamp, ...answerFields.map(f => r.answers[f.id])].map(escapeCsv).join(","),
        );
        return [header, ...lines].join("\n");
    }

    getSummary(): FormSummaryReport {
        const spec = this.getSpec();
        const answerFields = dataFields(spec.fields);
        const responses = this.listResponses();
        const fieldStats: FormFieldStat[] = answerFields.map(field => {
            const vals = responses
                .map(r => r.answers[field.id])
                .filter((v): v is string | number | boolean => v !== null && v !== undefined && v !== "");
            if (field.type === "number" || field.type === "rating") {
                const nums = vals.map(v => Number(v)).filter(n => Number.isFinite(n));
                const sum = nums.reduce((a, b) => a + b, 0);
                const ratingDistribution =
                    field.type === "rating"
                        ? {
                              "1": nums.filter(n => n === 1).length,
                              "2": nums.filter(n => n === 2).length,
                              "3": nums.filter(n => n === 3).length,
                              "4": nums.filter(n => n === 4).length,
                              "5": nums.filter(n => n === 5).length,
                          }
                        : undefined;
                return {
                    fieldId: field.id,
                    label: field.label,
                    type: field.type,
                    count: nums.length,
                    sum,
                    average: nums.length ? Math.round((sum / nums.length) * 100) / 100 : 0,
                    ...(ratingDistribution ? {ratingDistribution} : {}),
                };
            }
            if (field.type === "select" || field.type === "checkbox") {
                const counts: Record<string, number> = {};
                for (const v of vals) {
                    const key = typeof v === "boolean" ? (v ? "예" : "아니오") : String(v);
                    counts[key] = (counts[key] ?? 0) + 1;
                }
                return {
                    fieldId: field.id,
                    label: field.label,
                    type: field.type,
                    count: vals.length,
                    optionCounts: counts,
                };
            }
            return {
                fieldId: field.id,
                label: field.label,
                type: field.type,
                count: vals.length,
            };
        });
        return {
            formUnitId: this.unit.id,
            targetSheetId: spec.targetSheetId,
            totalResponses: responses.length,
            fieldStats,
        };
    }
}
