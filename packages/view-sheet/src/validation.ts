import type {EvalValue} from "./formula.js";

export type SheetValidationRule =
    | {type: "list"; options: string[]}
    | {type: "checkbox"}
    | {type: "number"; min?: number; max?: number};

export interface ValidationCheckResult {
    valid: boolean;
    message?: string;
}

/**
 * Serializes a Data Validation rule into the compact CRDT `validation` cell string field.
 * Examples:
 * - `{type: "list", options: ["초과 달성", "진행 중", "미달"]}` -> `"list:초과 달성|진행 중|미달"`
 * - `{type: "checkbox"}` -> `"checkbox"`
 * - `{type: "number", min: 0, max: 100}` -> `"number:0:100"`
 */
export function serializeValidationRule(rule: SheetValidationRule | null): string {
    if (!rule) return "";
    if (rule.type === "checkbox") return "checkbox";
    if (rule.type === "list") {
        const clean = rule.options.map(s => s.trim()).filter(Boolean);
        return clean.length > 0 ? `list:${clean.join("|")}` : "";
    }
    const minPart = rule.min !== undefined && Number.isFinite(rule.min) ? String(rule.min) : "";
    const maxPart = rule.max !== undefined && Number.isFinite(rule.max) ? String(rule.max) : "";
    return `number:${minPart}:${maxPart}`;
}

export function parseValidationRule(raw: unknown): SheetValidationRule | null {
    if (typeof raw !== "string") return null;
    const trimmed = raw.trim();
    if (!trimmed) return null;
    if (trimmed === "checkbox") return {type: "checkbox"};
    if (trimmed.startsWith("list:")) {
        const opts = trimmed
            .slice(5)
            .split("|")
            .map(s => s.trim())
            .filter(Boolean);
        return opts.length > 0 ? {type: "list", options: opts} : null;
    }
    if (trimmed.startsWith("number:")) {
        const [, minStr = "", maxStr = ""] = trimmed.split(":");
        const min = minStr !== "" && Number.isFinite(Number(minStr)) ? Number(minStr) : undefined;
        const max = maxStr !== "" && Number.isFinite(Number(maxStr)) ? Number(maxStr) : undefined;
        return {type: "number", min, max};
    }
    return null;
}

/**
 * Validates an evaluated spreadsheet cell value against its Data Validation rule.
 */
export function validateCellValue(value: EvalValue, rule: SheetValidationRule | null): ValidationCheckResult {
    if (!rule) return {valid: true};
    if (value === null || value === undefined || value === "") return {valid: true};

    if (rule.type === "checkbox") {
        if (typeof value === "boolean") return {valid: true};
        const s = String(value).trim().toLowerCase();
        if (s === "true" || s === "false") return {valid: true};
        return {valid: false, message: "체크박스(TRUE/FALSE) 값만 허용됩니다."};
    }

    if (rule.type === "list") {
        const s = String(value).trim();
        if (rule.options.includes(s)) return {valid: true};
        return {
            valid: false,
            message: `허용 목록(${rule.options.join(", ")})에 없는 값입니다: "${s}"`,
        };
    }

    if (rule.type === "number") {
        const num = typeof value === "number" ? value : Number(String(value).replace(/,/g, ""));
        if (!Number.isFinite(num)) {
            return {valid: false, message: "숫자 값만 입력할 수 있습니다."};
        }
        if (rule.min !== undefined && num < rule.min) {
            return {valid: false, message: `최솟값(${rule.min.toLocaleString()}) 이상이어야 합니다.`};
        }
        if (rule.max !== undefined && num > rule.max) {
            return {valid: false, message: `최댓값(${rule.max.toLocaleString()}) 이하이어야 합니다.`};
        }
        return {valid: true};
    }

    return {valid: true};
}
