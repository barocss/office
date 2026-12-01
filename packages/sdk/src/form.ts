import {DocUnit, SheetUnit, Workspace} from "@barocss/office-core";
import {syncCrossUnitBindings} from "./binding.js";

export type FormFieldType = "text" | "textarea" | "number" | "select" | "checkbox" | "date" | "rating";

export interface FormField {
    id: string;
    label: string;
    type: FormFieldType;
    required?: boolean;
    placeholder?: string;
    options?: string[];
}

export interface FormSpec {
    version: 1;
    title: string;
    description: string;
    targetSheetId: string;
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
}

export interface FormSummaryReport {
    formUnitId: string;
    targetSheetId: string;
    totalResponses: number;
    fieldStats: FormFieldStat[];
}

export const FORM_SPEC_PREFIX = "BAROCSS_FORM_V1:";

function defaultFormSpec(unitId: string, title?: string): FormSpec {
    return {
        version: 1,
        title: title || "새 입력 폼",
        description: "제출된 응답은 연결된 시트에 실시간으로 자동 기록됩니다.",
        targetSheetId: `sheet-${unitId.replace(/^form-/, "")}-responses`,
        submitLabel: "응답 제출",
        fields: [
            {id: "f-name", label: "이름 / 회사", type: "text", required: true, placeholder: "홍길동 (BaroCSS)"},
            {id: "f-category", label: "구분", type: "select", required: true, options: ["제품 피드백", "도입 문의", "기술 지원"]},
            {id: "f-rating", label: "만족도 (1-5)", type: "rating", required: true},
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

/**
 * High-level semantic Facade for BaroCSS Office Forms.
 * Stores a versioned JSON FormSpec inside a CRDT DocUnit and appends every
 * submitted response directly into the linked SheetUnit + syncs cross-unit bindings.
 */
export class FormFacade {
    readonly workspace: Workspace;
    readonly unit: DocUnit;

    constructor(workspace: Workspace, unit: DocUnit) {
        this.workspace = workspace;
        this.unit = unit;
    }

    get id(): string {
        return this.unit.id;
    }

    getSpec(): FormSpec {
        const raw = readRawDocText(this.unit);
        if (raw.startsWith(FORM_SPEC_PREFIX)) {
            try {
                const parsed = JSON.parse(raw.slice(FORM_SPEC_PREFIX.length)) as Partial<FormSpec>;
                if (parsed && Array.isArray(parsed.fields)) {
                    const meta = this.workspace.getUnitMeta(this.unit.id);
                    return {
                        version: 1,
                        title: typeof parsed.title === "string" ? parsed.title : meta?.title ?? "새 입력 폼",
                        description: typeof parsed.description === "string" ? parsed.description : "",
                        targetSheetId:
                            typeof parsed.targetSheetId === "string" && parsed.targetSheetId.trim()
                                ? parsed.targetSheetId.trim()
                                : `sheet-${this.unit.id.replace(/^form-/, "")}-responses`,
                        submitLabel: typeof parsed.submitLabel === "string" && parsed.submitLabel ? parsed.submitLabel : "응답 제출",
                        fields: parsed.fields,
                    };
                }
            } catch {
                // Fall back to default spec
            }
        }
        const meta = this.workspace.getUnitMeta(this.unit.id);
        return defaultFormSpec(this.unit.id, meta?.title);
    }

    setSpec(patch: Partial<Omit<FormSpec, "version">>): FormSpec {
        const current = this.getSpec();
        const next: FormSpec = {
            version: 1,
            title: patch.title !== undefined ? patch.title : current.title,
            description: patch.description !== undefined ? patch.description : current.description,
            targetSheetId:
                patch.targetSheetId !== undefined && patch.targetSheetId.trim()
                    ? patch.targetSheetId.trim()
                    : current.targetSheetId,
            submitLabel: patch.submitLabel !== undefined ? patch.submitLabel : current.submitLabel,
            fields: patch.fields !== undefined ? patch.fields : current.fields,
        };
        writeRawDocText(this.unit, `${FORM_SPEC_PREFIX}${JSON.stringify(next)}`);
        if (patch.title && this.workspace.getUnitMeta(this.unit.id)) {
            this.workspace.renameUnit(this.unit.id, patch.title);
        }
        return next;
    }

    addField(field: Omit<FormField, "id"> & {id?: string}): FormField {
        const spec = this.getSpec();
        const id = field.id || `f-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 5)}`;
        const created: FormField = {
            id,
            label: field.label,
            type: field.type,
            required: field.required ?? false,
            placeholder: field.placeholder,
            options: field.type === "select" ? (field.options?.length ? field.options : ["옵션 1", "옵션 2"]) : field.options,
        };
        this.setSpec({fields: [...spec.fields, created]});
        return created;
    }

    updateField(fieldId: string, patch: Partial<Omit<FormField, "id">>): FormSpec {
        const spec = this.getSpec();
        return this.setSpec({
            fields: spec.fields.map(f => (f.id === fieldId ? {...f, ...patch} : f)),
        });
    }

    removeField(fieldId: string): FormSpec {
        const spec = this.getSpec();
        return this.setSpec({
            fields: spec.fields.filter(f => f.id !== fieldId),
        });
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

        // Write header row cleanly on row 0
        sheet.setCell(0, 0, {value: "제출 시각", bold: true, fill: "#f1f5f9"});
        spec.fields.forEach((field, idx) => {
            sheet.setCell(0, idx + 1, {
                value: field.label,
                bold: true,
                fill: "#f1f5f9",
                align: field.type === "number" || field.type === "rating" ? "right" : "left",
            });
        });
        return sheet;
    }

    submitResponse(
        answers: Record<string, string | number | boolean | null | undefined>,
        options: {timestamp?: string} = {},
    ): FormSubmitResult {
        const spec = this.getSpec();
        for (const field of spec.fields) {
            if (!field.required) continue;
            const raw = answers[field.id] ?? answers[field.label];
            if (raw === undefined || raw === null || String(raw).trim() === "") {
                throw new Error(`필수 입력 항목이 비어 있습니다: ${field.label}`);
            }
        }

        const sheet = this.ensureTargetSheet();
        const existingEntries = sheet.readRange({row: 1, column: 0, rowCount: 999, columnCount: spec.fields.length + 2, limit: 10_000});
        let maxRow = 0;
        for (const entry of existingEntries) {
            if (entry.cell.value !== null && entry.cell.value !== undefined && String(entry.cell.value) !== "") {
                maxRow = Math.max(maxRow, entry.row);
            }
        }
        const targetRow = maxRow + 1;
        const timestamp = options.timestamp ?? new Date().toISOString().slice(0, 16).replace("T", " ");

        sheet.setCell(targetRow, 0, {value: timestamp});
        spec.fields.forEach((field, idx) => {
            const raw = answers[field.id] ?? answers[field.label];
            let coerced: string | number | boolean | null = null;
            if (raw === undefined || raw === null || raw === "") {
                coerced = field.type === "checkbox" ? false : null;
            } else if (field.type === "number" || field.type === "rating") {
                const n = Number(raw);
                coerced = Number.isFinite(n) ? n : String(raw);
            } else if (field.type === "checkbox") {
                coerced = Boolean(raw);
            } else {
                coerced = String(raw);
            }
            sheet.setCell(targetRow, idx + 1, {
                value: coerced,
                align: field.type === "number" || field.type === "rating" ? "right" : field.type === "checkbox" ? "center" : "left",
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

    listResponses(): FormResponseEntry[] {
        const spec = this.getSpec();
        if (!this.workspace.getUnitMeta(spec.targetSheetId)) return [];
        const sheet = this.workspace.requireSheetUnit(spec.targetSheetId);
        const entries = sheet.readRange({row: 1, column: 0, rowCount: 999, columnCount: spec.fields.length + 2, limit: 10_000});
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
            spec.fields.forEach((field, idx) => {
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

    getSummary(): FormSummaryReport {
        const spec = this.getSpec();
        const responses = this.listResponses();
        const fieldStats: FormFieldStat[] = spec.fields.map(field => {
            const vals = responses
                .map(r => r.answers[field.id])
                .filter((v): v is string | number | boolean => v !== null && v !== undefined && v !== "");
            if (field.type === "number" || field.type === "rating") {
                const nums = vals.map(v => Number(v)).filter(n => Number.isFinite(n));
                const sum = nums.reduce((a, b) => a + b, 0);
                return {
                    fieldId: field.id,
                    label: field.label,
                    type: field.type,
                    count: nums.length,
                    sum,
                    average: nums.length ? Math.round((sum / nums.length) * 100) / 100 : 0,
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
