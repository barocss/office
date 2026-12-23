import type {SheetUnit} from "@barocss/office-core";

export type EvalValue = number | string | boolean | null;

export interface CellCoord {
    row: number;
    col: number;
}

export function colIndexToLabel(col: number): string {
    let n = col + 1;
    let out = "";
    while (n > 0) {
        const rem = (n - 1) % 26;
        out = String.fromCharCode(65 + rem) + out;
        n = Math.floor((n - 1) / 26);
    }
    return out;
}

export function colLabelToIndex(label: string): number {
    let n = 0;
    const upper = label.toUpperCase();
    for (let i = 0; i < upper.length; i++) {
        const code = upper.charCodeAt(i);
        if (code < 65 || code > 90) return -1;
        n = n * 26 + (code - 64);
    }
    return n - 1;
}

export function parseCellRef(ref: string): CellCoord | null {
    const m = /^\$?([A-Za-z]{1,3})\$?([1-9]\d*)$/.exec(ref.trim());
    if (!m) return null;
    const col = colLabelToIndex(m[1]);
    const row = Number(m[2]) - 1;
    if (col < 0 || !Number.isSafeInteger(row) || row < 0) return null;
    return {row, col};
}

export function cellKey(row: number, col: number): string {
    return `${row}:${col}`;
}

type Token =
    | {type: "number"; value: number}
    | {type: "string"; value: string}
    | {type: "quotedIdent"; value: string}
    | {type: "ident"; value: string}
    | {type: "op"; value: string}
    | {type: "lparen"}
    | {type: "rparen"}
    | {type: "comma"}
    | {type: "colon"}
    | {type: "bang"};

function tokenize(expr: string): Token[] {
    const tokens: Token[] = [];
    let i = 0;
    while (i < expr.length) {
        const ch = expr[i];
        if (/\s/.test(ch)) {
            i++;
            continue;
        }
        if (ch === "(") { tokens.push({type: "lparen"}); i++; continue; }
        if (ch === ")") { tokens.push({type: "rparen"}); i++; continue; }
        if (ch === ",") { tokens.push({type: "comma"}); i++; continue; }
        if (ch === ":") { tokens.push({type: "colon"}); i++; continue; }
        if (ch === "!") { tokens.push({type: "bang"}); i++; continue; }
        if (ch === "'") {
            let s = "";
            i++;
            while (i < expr.length) {
                if (expr[i] === "'") {
                    if (expr[i + 1] === "'") {
                        s += "'";
                        i += 2;
                        continue;
                    }
                    break;
                }
                s += expr[i++];
            }
            if (expr[i] !== "'") throw new FormulaError("#ERROR!");
            i++;
            tokens.push({type: "quotedIdent", value: s});
            continue;
        }
        if (ch === '"') {
            let s = "";
            i++;
            while (i < expr.length) {
                if (expr[i] === '"') {
                    if (expr[i + 1] === '"') {
                        s += '"';
                        i += 2;
                        continue;
                    }
                    break;
                }
                s += expr[i++];
            }
            if (expr[i] !== '"') throw new FormulaError("#ERROR!");
            i++;
            tokens.push({type: "string", value: s});
            continue;
        }
        if (/[0-9.]/.test(ch)) {
            let numStr = "";
            while (i < expr.length && /[0-9.]/.test(expr[i])) numStr += expr[i++];
            const num = Number(numStr);
            if (!Number.isFinite(num)) throw new FormulaError("#ERROR!");
            tokens.push({type: "number", value: num});
            continue;
        }
        if (/[A-Za-z_$]/.test(ch)) {
            let id = "";
            while (i < expr.length && /[A-Za-z0-9_$-]/.test(expr[i])) {
                // Stop before '-' unless it's part of a sheet id before '!'
                if (expr[i] === "-") {
                    const rest = expr.slice(i);
                    if (!/^-[A-Za-z0-9_-]+!/.test(rest)) break;
                }
                id += expr[i++];
            }
            tokens.push({type: "ident", value: id});
            continue;
        }
        const two = expr.slice(i, i + 2);
        if (two === ">=" || two === "<=" || two === "!=" || two === "<>") {
            tokens.push({type: "op", value: two});
            i += 2;
            continue;
        }
        if ("+-*/=<>&^%".includes(ch)) {
            tokens.push({type: "op", value: ch});
            i++;
            continue;
        }
        throw new FormulaError("#ERROR!");
    }
    return tokens;
}

class FormulaError extends Error {
    readonly code: string;
    constructor(code: "#CYCLE!" | "#DIV/0!" | "#REF!" | "#NAME?" | "#VALUE!" | "#N/A" | "#ERROR!") {
        super(code);
        this.code = code;
    }
}

type AstNode =
    | {kind: "lit"; value: EvalValue}
    | {kind: "ref"; sheet?: string; coord: CellCoord}
    | {kind: "range"; sheet?: string; start: CellCoord; end: CellCoord}
    | {kind: "unary"; op: "-" | "+" | "%"; arg: AstNode}
    | {kind: "binary"; op: string; left: AstNode; right: AstNode}
    | {kind: "call"; fn: string; args: AstNode[]};

class Parser {
    private readonly tokens: Token[];
    private readonly namedRanges: Record<string, string>;
    private readonly expandingNames: Set<string>;
    private pos = 0;

    constructor(
        tokens: Token[],
        namedRanges: Record<string, string> = {},
        expandingNames: Set<string> = new Set(),
    ) {
        this.tokens = tokens;
        this.namedRanges = namedRanges;
        this.expandingNames = expandingNames;
    }

    private peek(): Token | undefined {
        return this.tokens[this.pos];
    }

    private next(): Token | undefined {
        return this.tokens[this.pos++];
    }

    parse(): AstNode {
        const node = this.parseComparison();
        if (this.pos < this.tokens.length) throw new FormulaError("#ERROR!");
        return node;
    }

    private parseComparison(): AstNode {
        let left = this.parseAddSub();
        while (
            this.peek()?.type === "op" &&
            ["=", "!=", "<>", "<", "<=", ">", ">="].includes((this.peek() as {type: "op"; value: string}).value)
        ) {
            const op = (this.next() as {type: "op"; value: string}).value;
            const right = this.parseAddSub();
            left = {kind: "binary", op, left, right};
        }
        return left;
    }

    private parseAddSub(): AstNode {
        let left = this.parseMulDiv();
        while (
            this.peek()?.type === "op" &&
            ["+", "-", "&"].includes((this.peek() as {type: "op"; value: string}).value)
        ) {
            const op = (this.next() as {type: "op"; value: string}).value;
            const right = this.parseMulDiv();
            left = {kind: "binary", op, left, right};
        }
        return left;
    }

    private parseMulDiv(): AstNode {
        let left = this.parseUnary();
        while (
            this.peek()?.type === "op" &&
            ["*", "/", "^"].includes((this.peek() as {type: "op"; value: string}).value)
        ) {
            const op = (this.next() as {type: "op"; value: string}).value;
            const right = this.parseUnary();
            left = {kind: "binary", op, left, right};
        }
        return left;
    }

    private parseUnary(): AstNode {
        const t = this.peek();
        if (t?.type === "op" && (t.value === "-" || t.value === "+")) {
            this.next();
            return {kind: "unary", op: t.value, arg: this.parseUnary()};
        }
        return this.parsePostfix();
    }

    private parsePostfix(): AstNode {
        let node = this.parsePrimary();
        while (this.peek()?.type === "op" && (this.peek() as {type: "op"; value: string}).value === "%") {
            this.next();
            node = {kind: "unary", op: "%", arg: node};
        }
        return node;
    }

    private parsePrimary(): AstNode {
        const t = this.next();
        if (!t) throw new FormulaError("#ERROR!");
        if (t.type === "number") return {kind: "lit", value: t.value};
        if (t.type === "string") return {kind: "lit", value: t.value};
        if (t.type === "lparen") {
            const inner = this.parseComparison();
            if (this.next()?.type !== "rparen") throw new FormulaError("#ERROR!");
            return inner;
        }
        if (t.type === "quotedIdent") {
            if (this.peek()?.type !== "bang") throw new FormulaError("#NAME?");
            this.next(); // consume '!'
            return this.parseRefOrRange(t.value);
        }
        if (t.type === "ident") {
            if (this.peek()?.type === "bang") {
                this.next(); // consume '!'
                return this.parseRefOrRange(t.value);
            }
            const upper = t.value.toUpperCase();
            if (upper === "TRUE") return {kind: "lit", value: true};
            if (upper === "FALSE") return {kind: "lit", value: false};

            // Function call: SUM(...)
            if (this.peek()?.type === "lparen") {
                this.next();
                const args: AstNode[] = [];
                if (this.peek()?.type !== "rparen") {
                    while (true) {
                        args.push(this.parseComparison());
                        if (this.peek()?.type === "comma") {
                            this.next();
                            continue;
                        }
                        break;
                    }
                }
                if (this.next()?.type !== "rparen") throw new FormulaError("#ERROR!");
                return {kind: "call", fn: upper, args};
            }

            // Named range lookup (e.g. =SUM(Q4_REVENUE), =B2 * TAX_RATE)
            const namedTarget = this.namedRanges[upper];
            if (namedTarget) {
                if (this.expandingNames.has(upper)) throw new FormulaError("#CYCLE!");
                const nextExpanding = new Set(this.expandingNames);
                nextExpanding.add(upper);
                const subTokens = tokenize(namedTarget);
                return new Parser(subTokens, this.namedRanges, nextExpanding).parse();
            }

            // Cell ref or range A1:B4
            const start = parseCellRef(t.value);
            if (!start) throw new FormulaError("#NAME?");
            if (this.peek()?.type === "colon") {
                this.next();
                const endTok = this.next();
                if (!endTok || endTok.type !== "ident") throw new FormulaError("#REF!");
                const end = parseCellRef(endTok.value);
                if (!end) throw new FormulaError("#REF!");
                return {kind: "range", start, end};
            }
            return {kind: "ref", coord: start};
        }
        throw new FormulaError("#ERROR!");
    }

    private parseRefOrRange(sheet: string): AstNode {
        const refTok = this.next();
        if (!refTok || refTok.type !== "ident") throw new FormulaError("#REF!");
        const start = parseCellRef(refTok.value);
        if (!start) throw new FormulaError("#REF!");
        if (this.peek()?.type === "colon") {
            this.next();
            const endTok = this.next();
            if (!endTok || endTok.type !== "ident") throw new FormulaError("#REF!");
            const end = parseCellRef(endTok.value);
            if (!end) throw new FormulaError("#REF!");
            return {kind: "range", sheet, start, end};
        }
        return {kind: "ref", sheet, coord: start};
    }
}

function toNumber(v: EvalValue): number {
    if (typeof v === "number") return v;
    if (typeof v === "boolean") return v ? 1 : 0;
    if (v === null || v === "") return 0;
    const n = Number(v);
    if (!Number.isFinite(n)) throw new FormulaError("#VALUE!");
    return n;
}

export type CustomFormulaFn = (args: EvalValue[]) => EvalValue;

export interface FormulaEvaluatorOptions {
    /** Map of sheet display names or IDs to SheetUnit instances for cross-sheet formulas (e.g. `Sheet2!B2`, `'피벗 요약'!C5`). */
    sheets?: Record<string, SheetUnit>;
    /** Optional named ranges map (case-insensitive, e.g. `{ Q4_REVENUE: "B2:B4", TAX_RATE: "E1" }`). */
    namedRanges?: Record<string, string>;
    /** Optional custom formula functions registered by SDK plugins (case-insensitive, e.g. `{ MARGIN: ([rev, cost]) => ... }`). */
    customFunctions?: Record<string, CustomFormulaFn>;
    /** Internal shared cycle-detection set across linked evaluators. */
    sharedVisiting?: Set<string>;
    /** Internal shared child evaluator cache across linked sheets. */
    sharedEvaluators?: Map<SheetUnit, SafeFormulaEvaluator>;
}

export interface SparklineData {
    type: "line" | "bar";
    values: number[];
}

export function parseSparklineValue(val: EvalValue): SparklineData | null {
    if (typeof val !== "string" || !val.startsWith("__SPARKLINE__:")) return null;
    const parts = val.split(":");
    if (parts.length < 3) return null;
    const type: "line" | "bar" = parts[1] === "bar" ? "bar" : "line";
    const values = parts[2]
        .split(",")
        .map(s => Number(s))
        .filter(n => Number.isFinite(n));
    return values.length > 0 ? {type, values} : null;
}

const REF_HIGHLIGHT_PALETTE = ["#2563eb", "#d97706", "#7c3aed", "#059669", "#db2777", "#0891b2"];

export interface FormulaReferenceHighlight {
    ref: string;
    sheet?: string;
    start: CellCoord;
    end: CellCoord;
    color: string;
}

/**
 * Extracts all cell and range references from a formula string for Excel-style colored grid highlights.
 */
export function extractFormulaReferences(formula: string): FormulaReferenceHighlight[] {
    const trimmed = formula.trim();
    if (!trimmed.startsWith("=")) return [];
    const body = trimmed.slice(1);
    const out: FormulaReferenceHighlight[] = [];
    const re = /(?:(?:'([^']+)'|([A-Za-z0-9_-]+))!)?(\$?[A-Za-z]{1,3}\$?[1-9]\d*)(?::(\$?[A-Za-z]{1,3}\$?[1-9]\d*))?/g;
    let idx = 0;
    for (const m of body.matchAll(re)) {
        const after = body[(m.index ?? 0) + m[0].length];
        if (after === "(" && !m[1] && !m[2] && !m[4]) continue;
        const start = parseCellRef(m[3]);
        if (!start) continue;
        const end = m[4] ? parseCellRef(m[4]) : start;
        if (!end) continue;
        out.push({
            ref: m[0],
            sheet: m[1] || m[2] || undefined,
            start: {row: Math.min(start.row, end.row), col: Math.min(start.col, end.col)},
            end: {row: Math.max(start.row, end.row), col: Math.max(start.col, end.col)},
            color: REF_HIGHLIGHT_PALETTE[idx % REF_HIGHLIGHT_PALETTE.length],
        });
        idx++;
    }
    return out;
}

function excelWildcardToRegExp(pattern: string): RegExp | null {
    let hasWildcard = false;
    let regexBody = "^";
    for (let i = 0; i < pattern.length; i++) {
        const ch = pattern[i];
        if (ch === "~" && i + 1 < pattern.length && (pattern[i + 1] === "*" || pattern[i + 1] === "?" || pattern[i + 1] === "~")) {
            regexBody += pattern[i + 1].replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
            i++;
            continue;
        }
        if (ch === "*") {
            hasWildcard = true;
            regexBody += "[\\s\\S]*";
            continue;
        }
        if (ch === "?") {
            hasWildcard = true;
            regexBody += "[\\s\\S]";
            continue;
        }
        regexBody += ch.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    }
    regexBody += "$";
    if (!hasWildcard && !pattern.includes("~")) return null;
    return new RegExp(regexBody, "i");
}

function lookupValueMatches(candidate: EvalValue, lookup: EvalValue): boolean {
    if (typeof lookup === "string") {
        const wc = excelWildcardToRegExp(lookup);
        if (wc) return wc.test(String(candidate ?? ""));
    }
    return String(candidate ?? "").toLowerCase() === String(lookup ?? "").toLowerCase();
}

/**
 * Safe, deterministic AST-based spreadsheet formula evaluator over SheetUnit (NO eval()).
 * Supports SUM, AVERAGE, MIN, MAX, COUNT, IF, SUMIFS, INDEX/MATCH, PMT, NPV, SPARKLINE,
 * cross-sheet references (`Sheet2!A1`, `'매출'!B2:B5`), and cycle detection.
 */
export class SafeFormulaEvaluator {
    private readonly unit: SheetUnit;
    private readonly sheets: Record<string, SheetUnit>;
    private readonly namedRanges: Record<string, string>;
    private readonly customFunctions: Record<string, CustomFormulaFn>;
    private readonly cache = new Map<string, EvalValue>();
    private readonly visiting: Set<string>;
    private readonly evaluators: Map<SheetUnit, SafeFormulaEvaluator>;

    constructor(unit: SheetUnit, options: FormulaEvaluatorOptions = {}) {
        this.unit = unit;
        this.sheets = options.sheets ?? {};
        this.namedRanges = {};
        if (options.namedRanges) {
            for (const [k, v] of Object.entries(options.namedRanges)) {
                this.namedRanges[k.trim().toUpperCase()] = v.trim();
            }
        }
        this.customFunctions = {};
        if (options.customFunctions) {
            for (const [k, fn] of Object.entries(options.customFunctions)) {
                this.customFunctions[k.trim().toUpperCase()] = fn;
            }
        }
        this.visiting = options.sharedVisiting ?? new Set<string>();
        this.evaluators = options.sharedEvaluators ?? new Map<SheetUnit, SafeFormulaEvaluator>();
        this.evaluators.set(unit, this);
    }

    private resolveSheetUnit(sheetName?: string): SheetUnit | null {
        if (!sheetName) return this.unit;
        const exact = this.sheets[sheetName];
        if (exact) return exact;
        const lower = sheetName.toLowerCase();
        if (this.unit.id.toLowerCase() === lower) return this.unit;
        for (const [key, u] of Object.entries(this.sheets)) {
            if (key.toLowerCase() === lower || u.id.toLowerCase() === lower) return u;
        }
        return null;
    }

    private evaluateTargetCell(sheetName: string | undefined, row: number, col: number): EvalValue {
        const target = this.resolveSheetUnit(sheetName);
        if (!target) return "#REF!";
        if (target === this.unit) return this.evaluateCell(row, col);
        let child = this.evaluators.get(target);
        if (!child) {
            child = new SafeFormulaEvaluator(target, {
                sheets: this.sheets,
                namedRanges: this.namedRanges,
                customFunctions: this.customFunctions,
                sharedVisiting: this.visiting,
                sharedEvaluators: this.evaluators,
            });
            this.evaluators.set(target, child);
        }
        return child.evaluateCell(row, col);
    }

    evaluateCell(row: number, col: number): EvalValue {
        const key = cellKey(row, col);
        const visitKey = `${this.unit.id}:${key}`;
        if (this.cache.has(key)) return this.cache.get(key)!;
        if (this.visiting.has(visitKey)) return "#CYCLE!";

        if (row < 0 || col < 0 || row >= this.unit.rows || col >= this.unit.columns) {
            return "#REF!";
        }

        this.visiting.add(visitKey);
        try {
            const cell = this.unit.getCell(row, col);
            const rawFormula = typeof cell.formula === "string" ? cell.formula.trim() : "";
            let result: EvalValue;

            if (rawFormula.startsWith("=")) {
                result = this.evalExpression(rawFormula.slice(1));
            } else if (typeof cell.value === "string" && cell.value.trim().startsWith("=")) {
                result = this.evalExpression(cell.value.trim().slice(1));
            } else {
                result = (cell.value as EvalValue) ?? null;
            }

            this.cache.set(key, result);
            return result;
        } finally {
            this.visiting.delete(visitKey);
        }
    }

    evalExpression(expr: string): EvalValue {
        try {
            const ast = new Parser(tokenize(expr), this.namedRanges).parse();
            return this.evalNode(ast);
        } catch (err) {
            if (err instanceof FormulaError) return err.code;
            return "#ERROR!";
        }
    }

    private collectAllValues(args: AstNode[]): EvalValue[] {
        const vals: EvalValue[] = [];
        for (const arg of args) {
            if (arg.kind === "range") {
                const r0 = Math.min(arg.start.row, arg.end.row);
                const r1 = Math.max(arg.start.row, arg.end.row);
                const c0 = Math.min(arg.start.col, arg.end.col);
                const c1 = Math.max(arg.start.col, arg.end.col);
                if ((r1 - r0 + 1) * (c1 - c0 + 1) > 10_000) throw new FormulaError("#REF!");
                for (let r = r0; r <= r1; r++) {
                    for (let c = c0; c <= c1; c++) {
                        vals.push(this.evaluateTargetCell(arg.sheet, r, c));
                    }
                }
            } else {
                vals.push(this.evalNode(arg));
            }
        }
        return vals;
    }

    private matchesCriteria(val: EvalValue, criteria: EvalValue): boolean {
        if (typeof criteria === "string") {
            const m = /^(>=|<=|<>|!=|>|<|=)(.*)$/.exec(criteria.trim());
            if (m) {
                const op = m[1];
                const rhsRaw = m[2].trim();
                const rhsNum = Number(rhsRaw);
                if (!Number.isNaN(rhsNum) && rhsRaw !== "") {
                    if (typeof val !== "number") return false;
                    if (op === ">=") return val >= rhsNum;
                    if (op === "<=") return val <= rhsNum;
                    if (op === ">") return val > rhsNum;
                    if (op === "<") return val < rhsNum;
                    if (op === "=") return val === rhsNum;
                    return val !== rhsNum;
                }
                const strVal = val === null ? "" : String(val);
                const wc = excelWildcardToRegExp(rhsRaw);
                if (wc) {
                    const matched = wc.test(strVal);
                    return op === "=" ? matched : !matched;
                }
                const eq = strVal.toLowerCase() === rhsRaw.toLowerCase();
                return op === "=" ? eq : !eq;
            }
            const wc = excelWildcardToRegExp(criteria);
            if (wc) return wc.test(String(val ?? ""));
            return String(val ?? "").toLowerCase() === criteria.toLowerCase();
        }
        return val === criteria;
    }

    private collectNumericValues(args: AstNode[]): number[] {
        const nums: number[] = [];
        for (const arg of args) {
            if (arg.kind === "range") {
                const r0 = Math.min(arg.start.row, arg.end.row);
                const r1 = Math.max(arg.start.row, arg.end.row);
                const c0 = Math.min(arg.start.col, arg.end.col);
                const c1 = Math.max(arg.start.col, arg.end.col);
                if ((r1 - r0 + 1) * (c1 - c0 + 1) > 10_000) throw new FormulaError("#REF!");
                for (let r = r0; r <= r1; r++) {
                    for (let c = c0; c <= c1; c++) {
                        const v = this.evaluateTargetCell(arg.sheet, r, c);
                        if (typeof v === "string" && v.startsWith("#")) throw new FormulaError(v as "#ERROR!");
                        if (typeof v === "number") nums.push(v);
                    }
                }
            } else {
                const v = this.evalNode(arg);
                if (typeof v === "string" && v.startsWith("#")) throw new FormulaError(v as "#ERROR!");
                if (typeof v === "number") nums.push(v);
            }
        }
        return nums;
    }

    private evalNode(node: AstNode): EvalValue {
        switch (node.kind) {
            case "lit":
                return node.value;
            case "ref": {
                const v = this.evaluateTargetCell(node.sheet, node.coord.row, node.coord.col);
                if (typeof v === "string" && v.startsWith("#")) throw new FormulaError(v as "#ERROR!");
                return v;
            }
            case "range":
                throw new FormulaError("#VALUE!");
            case "unary": {
                const v = toNumber(this.evalNode(node.arg));
                if (node.op === "%") return v / 100;
                return node.op === "-" ? -v : v;
            }
            case "binary": {
                const l = this.evalNode(node.left);
                const r = this.evalNode(node.right);
                switch (node.op) {
                    case "+": return toNumber(l) + toNumber(r);
                    case "-": return toNumber(l) - toNumber(r);
                    case "*": return toNumber(l) * toNumber(r);
                    case "/": {
                        const denom = toNumber(r);
                        if (denom === 0) throw new FormulaError("#DIV/0!");
                        return toNumber(l) / denom;
                    }
                    case "^": return Math.pow(toNumber(l), toNumber(r));
                    case "&": return `${l ?? ""}${r ?? ""}`;
                    case "=":
                        return typeof l === "string" && typeof r === "string"
                            ? l.toLowerCase() === r.toLowerCase()
                            : l === r;
                    case "!=":
                    case "<>":
                        return typeof l === "string" && typeof r === "string"
                            ? l.toLowerCase() !== r.toLowerCase()
                            : l !== r;
                    case "<": return toNumber(l) < toNumber(r);
                    case "<=": return toNumber(l) <= toNumber(r);
                    case ">": return toNumber(l) > toNumber(r);
                    case ">=": return toNumber(l) >= toNumber(r);
                    default: throw new FormulaError("#ERROR!");
                }
            }
            case "call": {
                switch (node.fn) {
                    case "SUM":
                        return this.collectNumericValues(node.args).reduce((a, b) => a + b, 0);
                    case "AVERAGE": {
                        const nums = this.collectNumericValues(node.args);
                        if (!nums.length) throw new FormulaError("#DIV/0!");
                        return nums.reduce((a, b) => a + b, 0) / nums.length;
                    }
                    case "MIN": {
                        const nums = this.collectNumericValues(node.args);
                        return nums.length ? Math.min(...nums) : 0;
                    }
                    case "MAX": {
                        const nums = this.collectNumericValues(node.args);
                        return nums.length ? Math.max(...nums) : 0;
                    }
                    case "COUNT":
                        return this.collectNumericValues(node.args).length;
                    case "ROUND": {
                        if (node.args.length < 1) throw new FormulaError("#ERROR!");
                        const v = toNumber(this.evalNode(node.args[0]));
                        const digits = node.args[1] ? toNumber(this.evalNode(node.args[1])) : 0;
                        const factor = 10 ** digits;
                        return Math.round(v * factor) / factor;
                    }
                    case "IF": {
                        if (node.args.length < 2) throw new FormulaError("#ERROR!");
                        const cond = Boolean(this.evalNode(node.args[0]));
                        return cond
                            ? this.evalNode(node.args[1])
                            : node.args[2]
                                ? this.evalNode(node.args[2])
                                : false;
                    }
                    case "IFERROR": {
                        if (node.args.length < 2) throw new FormulaError("#ERROR!");
                        try {
                            const v = this.evalNode(node.args[0]);
                            if (typeof v === "string" && v.startsWith("#")) return this.evalNode(node.args[1]);
                            return v;
                        } catch {
                            return this.evalNode(node.args[1]);
                        }
                    }
                    case "COUNTA":
                        return this.collectAllValues(node.args).filter(v => v !== null && v !== "").length;
                    case "ABS":
                        if (node.args.length < 1) throw new FormulaError("#ERROR!");
                        return Math.abs(toNumber(this.evalNode(node.args[0])));
                    case "FLOOR":
                        if (node.args.length < 1) throw new FormulaError("#ERROR!");
                        return Math.floor(toNumber(this.evalNode(node.args[0])));
                    case "CEIL":
                    case "CEILING":
                        if (node.args.length < 1) throw new FormulaError("#ERROR!");
                        return Math.ceil(toNumber(this.evalNode(node.args[0])));
                    case "SQRT": {
                        if (node.args.length < 1) throw new FormulaError("#ERROR!");
                        const v = toNumber(this.evalNode(node.args[0]));
                        if (v < 0) throw new FormulaError("#VALUE!");
                        return Math.sqrt(v);
                    }
                    case "POWER":
                        if (node.args.length < 2) throw new FormulaError("#ERROR!");
                        return Math.pow(toNumber(this.evalNode(node.args[0])), toNumber(this.evalNode(node.args[1])));
                    case "MEDIAN": {
                        const nums = this.collectNumericValues(node.args).sort((a, b) => a - b);
                        if (!nums.length) throw new FormulaError("#DIV/0!");
                        const mid = Math.floor(nums.length / 2);
                        return nums.length % 2 === 1 ? nums[mid] : (nums[mid - 1] + nums[mid]) / 2;
                    }
                    case "CONCAT":
                    case "CONCATENATE":
                        return this.collectAllValues(node.args)
                            .map(v => (v === null ? "" : String(v)))
                            .join("");
                    case "LEN":
                        if (node.args.length < 1) throw new FormulaError("#ERROR!");
                        return String(this.evalNode(node.args[0]) ?? "").length;
                    case "UPPER":
                        if (node.args.length < 1) throw new FormulaError("#ERROR!");
                        return String(this.evalNode(node.args[0]) ?? "").toUpperCase();
                    case "LOWER":
                        if (node.args.length < 1) throw new FormulaError("#ERROR!");
                        return String(this.evalNode(node.args[0]) ?? "").toLowerCase();
                    case "AND":
                        return this.collectAllValues(node.args).every(v => Boolean(v));
                    case "OR":
                        return this.collectAllValues(node.args).some(v => Boolean(v));
                    case "NOT":
                        if (node.args.length < 1) throw new FormulaError("#ERROR!");
                        return !Boolean(this.evalNode(node.args[0]));
                    case "COUNTIF": {
                        if (node.args.length < 2) throw new FormulaError("#ERROR!");
                        const vals = this.collectAllValues([node.args[0]]);
                        const criteria = this.evalNode(node.args[1]);
                        return vals.filter(v => this.matchesCriteria(v, criteria)).length;
                    }
                    case "SUMIF": {
                        if (node.args.length < 2) throw new FormulaError("#ERROR!");
                        const condVals = this.collectAllValues([node.args[0]]);
                        const criteria = this.evalNode(node.args[1]);
                        const sumVals = node.args[2] ? this.collectAllValues([node.args[2]]) : condVals;
                        let total = 0;
                        for (let i = 0; i < condVals.length; i++) {
                            if (this.matchesCriteria(condVals[i], criteria) && typeof sumVals[i] === "number") {
                                total += sumVals[i] as number;
                            }
                        }
                        return total;
                    }
                    case "VLOOKUP": {
                        if (node.args.length < 3 || node.args[1].kind !== "range") throw new FormulaError("#ERROR!");
                        const lookup = this.evalNode(node.args[0]);
                        const range = node.args[1];
                        const colIdx = Math.floor(toNumber(this.evalNode(node.args[2])));
                        const r0 = Math.min(range.start.row, range.end.row);
                        const r1 = Math.max(range.start.row, range.end.row);
                        const c0 = Math.min(range.start.col, range.end.col);
                        const c1 = Math.max(range.start.col, range.end.col);
                        if (colIdx < 1 || c0 + colIdx - 1 > c1) throw new FormulaError("#REF!");
                        for (let r = r0; r <= r1; r++) {
                            const keyVal = this.evaluateTargetCell(range.sheet, r, c0);
                            if (lookupValueMatches(keyVal, lookup)) {
                                return this.evaluateTargetCell(range.sheet, r, c0 + colIdx - 1);
                            }
                        }
                        throw new FormulaError("#VALUE!");
                    }
                    case "SUMIFS": {
                        if (node.args.length < 3 || (node.args.length - 1) % 2 !== 0) throw new FormulaError("#ERROR!");
                        const sumVals = this.collectAllValues([node.args[0]]);
                        const pairs: Array<{vals: EvalValue[]; crit: EvalValue}> = [];
                        for (let p = 1; p < node.args.length; p += 2) {
                            pairs.push({
                                vals: this.collectAllValues([node.args[p]]),
                                crit: this.evalNode(node.args[p + 1]),
                            });
                        }
                        let total = 0;
                        for (let i = 0; i < sumVals.length; i++) {
                            if (typeof sumVals[i] !== "number") continue;
                            if (pairs.every(pr => this.matchesCriteria(pr.vals[i] ?? null, pr.crit))) {
                                total += sumVals[i] as number;
                            }
                        }
                        return total;
                    }
                    case "AVERAGEIF": {
                        if (node.args.length < 2) throw new FormulaError("#ERROR!");
                        const condVals = this.collectAllValues([node.args[0]]);
                        const criteria = this.evalNode(node.args[1]);
                        const avgVals = node.args[2] ? this.collectAllValues([node.args[2]]) : condVals;
                        let total = 0;
                        let cnt = 0;
                        for (let i = 0; i < condVals.length; i++) {
                            if (this.matchesCriteria(condVals[i], criteria) && typeof avgVals[i] === "number") {
                                total += avgVals[i] as number;
                                cnt++;
                            }
                        }
                        if (cnt === 0) throw new FormulaError("#DIV/0!");
                        return total / cnt;
                    }
                    case "INDEX": {
                        if (node.args.length < 2 || node.args[0].kind !== "range") throw new FormulaError("#ERROR!");
                        const range = node.args[0];
                        const rowIdx = Math.floor(toNumber(this.evalNode(node.args[1])));
                        const colIdx = node.args[2] ? Math.floor(toNumber(this.evalNode(node.args[2]))) : 1;
                        const r0 = Math.min(range.start.row, range.end.row);
                        const r1 = Math.max(range.start.row, range.end.row);
                        const c0 = Math.min(range.start.col, range.end.col);
                        const c1 = Math.max(range.start.col, range.end.col);
                        if (rowIdx < 1 || r0 + rowIdx - 1 > r1 || colIdx < 1 || c0 + colIdx - 1 > c1) {
                            throw new FormulaError("#REF!");
                        }
                        return this.evaluateTargetCell(range.sheet, r0 + rowIdx - 1, c0 + colIdx - 1);
                    }
                    case "MATCH": {
                        if (node.args.length < 2) throw new FormulaError("#ERROR!");
                        const lookup = this.evalNode(node.args[0]);
                        const vals = this.collectAllValues([node.args[1]]);
                        for (let i = 0; i < vals.length; i++) {
                            if (lookupValueMatches(vals[i], lookup)) {
                                return i + 1;
                            }
                        }
                        throw new FormulaError("#VALUE!");
                    }
                    case "PMT": {
                        if (node.args.length < 3) throw new FormulaError("#ERROR!");
                        const rate = toNumber(this.evalNode(node.args[0]));
                        const nper = toNumber(this.evalNode(node.args[1]));
                        const pv = toNumber(this.evalNode(node.args[2]));
                        if (nper <= 0) throw new FormulaError("#VALUE!");
                        if (rate === 0) return -(pv / nper);
                        const factor = Math.pow(1 + rate, nper);
                        return -(pv * rate * factor) / (factor - 1);
                    }
                    case "NPV": {
                        if (node.args.length < 2) throw new FormulaError("#ERROR!");
                        const rate = toNumber(this.evalNode(node.args[0]));
                        const cashflows = this.collectNumericValues(node.args.slice(1));
                        return cashflows.reduce((acc, cf, i) => acc + cf / Math.pow(1 + rate, i + 1), 0);
                    }
                    case "LEFT": {
                        if (node.args.length < 1) throw new FormulaError("#ERROR!");
                        const s = String(this.evalNode(node.args[0]) ?? "");
                        const n = node.args[1] ? Math.max(0, Math.floor(toNumber(this.evalNode(node.args[1])))) : 1;
                        return s.slice(0, n);
                    }
                    case "RIGHT": {
                        if (node.args.length < 1) throw new FormulaError("#ERROR!");
                        const s = String(this.evalNode(node.args[0]) ?? "");
                        const n = node.args[1] ? Math.max(0, Math.floor(toNumber(this.evalNode(node.args[1])))) : 1;
                        return n === 0 ? "" : s.slice(-n);
                    }
                    case "MID": {
                        if (node.args.length < 3) throw new FormulaError("#ERROR!");
                        const s = String(this.evalNode(node.args[0]) ?? "");
                        const start = Math.max(1, Math.floor(toNumber(this.evalNode(node.args[1]))));
                        const count = Math.max(0, Math.floor(toNumber(this.evalNode(node.args[2]))));
                        return s.slice(start - 1, start - 1 + count);
                    }
                    case "TRIM":
                        if (node.args.length < 1) throw new FormulaError("#ERROR!");
                        return String(this.evalNode(node.args[0]) ?? "").trim().replace(/\s+/g, " ");
                    case "MOD": {
                        if (node.args.length < 2) throw new FormulaError("#ERROR!");
                        const a = toNumber(this.evalNode(node.args[0]));
                        const b = toNumber(this.evalNode(node.args[1]));
                        if (b === 0) throw new FormulaError("#DIV/0!");
                        return a % b;
                    }
                    case "SPARKLINE": {
                        if (node.args.length < 1) throw new FormulaError("#ERROR!");
                        const nums = this.collectNumericValues([node.args[0]]);
                        if (nums.length === 0) return "";
                        const chartType = node.args[1] && String(this.evalNode(node.args[1]) ?? "").toLowerCase() === "bar" ? "bar" : "line";
                        return `__SPARKLINE__:${chartType}:${nums.join(",")}`;
                    }
                    case "XLOOKUP": {
                        if (node.args.length < 3) throw new FormulaError("#ERROR!");
                        const lookup = this.evalNode(node.args[0]);
                        const lookupVals = this.collectAllValues([node.args[1]]);
                        const returnVals = this.collectAllValues([node.args[2]]);
                        const notFound = node.args[3] ? this.evalNode(node.args[3]) : null;
                        for (let i = 0; i < lookupVals.length; i++) {
                            if (lookupValueMatches(lookupVals[i], lookup)) {
                                return returnVals[i] ?? null;
                            }
                        }
                        if (node.args[3]) return notFound;
                        throw new FormulaError("#VALUE!");
                    }
                    case "IFS": {
                        if (node.args.length < 2 || node.args.length % 2 !== 0) throw new FormulaError("#ERROR!");
                        for (let i = 0; i < node.args.length; i += 2) {
                            if (Boolean(this.evalNode(node.args[i]))) {
                                return this.evalNode(node.args[i + 1]);
                            }
                        }
                        throw new FormulaError("#VALUE!");
                    }
                    case "SWITCH": {
                        if (node.args.length < 3) throw new FormulaError("#ERROR!");
                        const target = this.evalNode(node.args[0]);
                        let i = 1;
                        for (; i + 1 < node.args.length; i += 2) {
                            const cand = this.evalNode(node.args[i]);
                            if (cand === target || String(cand ?? "").toLowerCase() === String(target ?? "").toLowerCase()) {
                                return this.evalNode(node.args[i + 1]);
                            }
                        }
                        if (i < node.args.length) return this.evalNode(node.args[i]);
                        throw new FormulaError("#VALUE!");
                    }
                    case "ISBLANK": {
                        if (node.args.length < 1) throw new FormulaError("#ERROR!");
                        const v = this.evalNode(node.args[0]);
                        return v === null || v === "";
                    }
                    case "ISNUMBER": {
                        if (node.args.length < 1) throw new FormulaError("#ERROR!");
                        return typeof this.evalNode(node.args[0]) === "number";
                    }
                    case "ISTEXT": {
                        if (node.args.length < 1) throw new FormulaError("#ERROR!");
                        const v = this.evalNode(node.args[0]);
                        return typeof v === "string" && !v.startsWith("#");
                    }
                    case "ISERROR": {
                        if (node.args.length < 1) throw new FormulaError("#ERROR!");
                        try {
                            const v = this.evalNode(node.args[0]);
                            return typeof v === "string" && /^#[A-Z0-9/]+[!?]$/.test(v);
                        } catch {
                            return true;
                        }
                    }
                    case "COUNTBLANK": {
                        const vals = this.collectAllValues(node.args);
                        return vals.filter(v => v === null || v === "").length;
                    }
                    case "COUNTIFS": {
                        if (node.args.length < 2 || node.args.length % 2 !== 0) throw new FormulaError("#ERROR!");
                        const pairs: Array<{vals: EvalValue[]; crit: EvalValue}> = [];
                        for (let i = 0; i < node.args.length; i += 2) {
                            pairs.push({
                                vals: this.collectAllValues([node.args[i]]),
                                crit: this.evalNode(node.args[i + 1]),
                            });
                        }
                        const len = pairs[0].vals.length;
                        let count = 0;
                        for (let r = 0; r < len; r++) {
                            if (pairs.every(p => this.matchesCriteria(p.vals[r] ?? null, p.crit))) count++;
                        }
                        return count;
                    }
                    case "AVERAGEIFS": {
                        if (node.args.length < 3 || node.args.length % 2 !== 1) throw new FormulaError("#ERROR!");
                        const avgVals = this.collectAllValues([node.args[0]]);
                        const pairs: Array<{vals: EvalValue[]; crit: EvalValue}> = [];
                        for (let i = 1; i < node.args.length; i += 2) {
                            pairs.push({
                                vals: this.collectAllValues([node.args[i]]),
                                crit: this.evalNode(node.args[i + 1]),
                            });
                        }
                        let sum = 0;
                        let count = 0;
                        for (let r = 0; r < avgVals.length; r++) {
                            if (typeof avgVals[r] === "number" && pairs.every(p => this.matchesCriteria(p.vals[r] ?? null, p.crit))) {
                                sum += avgVals[r] as number;
                                count++;
                            }
                        }
                        if (count === 0) throw new FormulaError("#DIV/0!");
                        return sum / count;
                    }
                    case "SUMPRODUCT": {
                        if (node.args.length < 1) throw new FormulaError("#ERROR!");
                        const arrays = node.args.map(arg => this.collectAllValues([arg]));
                        const len = arrays[0].length;
                        if (arrays.some(arr => arr.length !== len)) throw new FormulaError("#VALUE!");
                        let total = 0;
                        for (let i = 0; i < len; i++) {
                            let prod = 1;
                            for (const arr of arrays) {
                                const v = arr[i];
                                prod *= typeof v === "number" ? v : typeof v === "boolean" ? (v ? 1 : 0) : 0;
                            }
                            total += prod;
                        }
                        return total;
                    }
                    case "STDEV":
                    case "VAR": {
                        const nums = this.collectNumericValues(node.args);
                        if (nums.length < 2) throw new FormulaError("#DIV/0!");
                        const mean = nums.reduce((a, b) => a + b, 0) / nums.length;
                        const variance = nums.reduce((a, b) => a + (b - mean) ** 2, 0) / (nums.length - 1);
                        return node.fn === "VAR" ? variance : Math.sqrt(variance);
                    }
                    case "ROUNDUP":
                    case "ROUNDDOWN": {
                        if (node.args.length < 1) throw new FormulaError("#ERROR!");
                        const v = toNumber(this.evalNode(node.args[0]));
                        const digits = node.args[1] ? Math.trunc(toNumber(this.evalNode(node.args[1]))) : 0;
                        const factor = 10 ** digits;
                        if (node.fn === "ROUNDUP") {
                            return (v >= 0 ? Math.ceil(v * factor) : Math.floor(v * factor)) / factor;
                        }
                        return Math.trunc(v * factor) / factor;
                    }
                    case "INT":
                        if (node.args.length < 1) throw new FormulaError("#ERROR!");
                        return Math.floor(toNumber(this.evalNode(node.args[0])));
                    case "SIGN": {
                        if (node.args.length < 1) throw new FormulaError("#ERROR!");
                        const v = toNumber(this.evalNode(node.args[0]));
                        return v > 0 ? 1 : v < 0 ? -1 : 0;
                    }
                    case "LN":
                    case "LOG": {
                        if (node.args.length < 1) throw new FormulaError("#ERROR!");
                        const v = toNumber(this.evalNode(node.args[0]));
                        if (v <= 0) throw new FormulaError("#VALUE!");
                        if (node.fn === "LN") return Math.log(v);
                        const base = node.args[1] ? toNumber(this.evalNode(node.args[1])) : 10;
                        if (base <= 0 || base === 1) throw new FormulaError("#VALUE!");
                        return Math.log(v) / Math.log(base);
                    }
                    case "SUBSTITUTE": {
                        if (node.args.length < 3) throw new FormulaError("#ERROR!");
                        const text = String(this.evalNode(node.args[0]) ?? "");
                        const oldText = String(this.evalNode(node.args[1]) ?? "");
                        const newText = String(this.evalNode(node.args[2]) ?? "");
                        if (!oldText) return text;
                        return text.split(oldText).join(newText);
                    }
                    case "TEXTJOIN": {
                        if (node.args.length < 3) throw new FormulaError("#ERROR!");
                        const delim = String(this.evalNode(node.args[0]) ?? "");
                        const ignoreEmpty = Boolean(this.evalNode(node.args[1]));
                        const vals = this.collectAllValues(node.args.slice(2)).map(v => (v === null ? "" : String(v)));
                        return (ignoreEmpty ? vals.filter(s => s !== "") : vals).join(delim);
                    }
                    case "FIND": {
                        if (node.args.length < 2) throw new FormulaError("#ERROR!");
                        const needle = String(this.evalNode(node.args[0]) ?? "");
                        const hay = String(this.evalNode(node.args[1]) ?? "");
                        const start = node.args[2] ? Math.max(1, Math.floor(toNumber(this.evalNode(node.args[2])))) : 1;
                        const idx = hay.indexOf(needle, start - 1);
                        if (idx < 0) throw new FormulaError("#VALUE!");
                        return idx + 1;
                    }
                    case "PROPER": {
                        if (node.args.length < 1) throw new FormulaError("#ERROR!");
                        return String(this.evalNode(node.args[0]) ?? "").replace(
                            /\b([a-zA-Z])([a-zA-Z]*)/g,
                            (_, a: string, b: string) => a.toUpperCase() + b.toLowerCase(),
                        );
                    }
                    case "REPT": {
                        if (node.args.length < 2) throw new FormulaError("#ERROR!");
                        const s = String(this.evalNode(node.args[0]) ?? "");
                        const n = Math.max(0, Math.min(200, Math.floor(toNumber(this.evalNode(node.args[1])))));
                        return s.repeat(n);
                    }
                    case "TODAY": {
                        const d = new Date();
                        const y = d.getFullYear();
                        const m = String(d.getMonth() + 1).padStart(2, "0");
                        const day = String(d.getDate()).padStart(2, "0");
                        return `${y}-${m}-${day}`;
                    }
                    case "DATE": {
                        if (node.args.length < 3) throw new FormulaError("#ERROR!");
                        const y = Math.trunc(toNumber(this.evalNode(node.args[0])));
                        const m = Math.trunc(toNumber(this.evalNode(node.args[1])));
                        const day = Math.trunc(toNumber(this.evalNode(node.args[2])));
                        const dt = new Date(Date.UTC(y, m - 1, day));
                        return `${dt.getUTCFullYear()}-${String(dt.getUTCMonth() + 1).padStart(2, "0")}-${String(dt.getUTCDate()).padStart(2, "0")}`;
                    }
                    case "IFNA": {
                        if (node.args.length < 2) throw new FormulaError("#ERROR!");
                        try {
                            const v = this.evalNode(node.args[0]);
                            if (v === "#N/A" || v === "#VALUE!") return this.evalNode(node.args[1]);
                            return v;
                        } catch (err) {
                            if (err instanceof FormulaError && (err.code === "#N/A" || err.code === "#VALUE!")) {
                                return this.evalNode(node.args[1]);
                            }
                            throw err;
                        }
                    }
                    case "NA":
                        throw new FormulaError("#N/A");
                    case "CHOOSE": {
                        if (node.args.length < 2) throw new FormulaError("#ERROR!");
                        const idx = Math.floor(toNumber(this.evalNode(node.args[0])));
                        if (idx < 1 || idx >= node.args.length) throw new FormulaError("#VALUE!");
                        return this.evalNode(node.args[idx]);
                    }
                    case "LARGE":
                    case "SMALL": {
                        if (node.args.length < 2) throw new FormulaError("#ERROR!");
                        const nums = this.collectNumericValues([node.args[0]]).sort((a, b) =>
                            node.fn === "LARGE" ? b - a : a - b,
                        );
                        const k = Math.floor(toNumber(this.evalNode(node.args[1])));
                        if (k < 1 || k > nums.length) throw new FormulaError("#VALUE!");
                        return nums[k - 1];
                    }
                    case "RANK": {
                        if (node.args.length < 2) throw new FormulaError("#ERROR!");
                        const target = toNumber(this.evalNode(node.args[0]));
                        const nums = this.collectNumericValues([node.args[1]]);
                        const asc = node.args[2] ? toNumber(this.evalNode(node.args[2])) !== 0 : false;
                        if (!nums.includes(target)) throw new FormulaError("#N/A");
                        const sorted = [...nums].sort((a, b) => (asc ? a - b : b - a));
                        return sorted.indexOf(target) + 1;
                    }
                    case "ROWS":
                    case "COLUMNS": {
                        if (node.args.length < 1) throw new FormulaError("#ERROR!");
                        const arg = node.args[0];
                        if (arg.kind === "range") {
                            return node.fn === "ROWS"
                                ? Math.abs(arg.end.row - arg.start.row) + 1
                                : Math.abs(arg.end.col - arg.start.col) + 1;
                        }
                        if (arg.kind === "ref") return 1;
                        throw new FormulaError("#VALUE!");
                    }
                    case "YEAR":
                    case "MONTH":
                    case "DAY": {
                        if (node.args.length < 1) throw new FormulaError("#ERROR!");
                        const raw = String(this.evalNode(node.args[0]) ?? "").trim();
                        const m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(raw);
                        if (!m) throw new FormulaError("#VALUE!");
                        if (node.fn === "YEAR") return Number(m[1]);
                        if (node.fn === "MONTH") return Number(m[2]);
                        return Number(m[3]);
                    }
                    default: {
                        const custom = this.customFunctions[node.fn];
                        if (custom) {
                            const evaluatedArgs = this.collectAllValues(node.args);
                            try {
                                const res = custom(evaluatedArgs);
                                return res ?? null;
                            } catch (err) {
                                if (err instanceof FormulaError) throw err;
                                throw new FormulaError("#VALUE!");
                            }
                        }
                        throw new FormulaError("#NAME?");
                    }
                }
            }
        }
    }
}

export function evaluateSheetCell(unit: SheetUnit, row: number, col: number): EvalValue {
    return new SafeFormulaEvaluator(unit).evaluateCell(row, col);
}
