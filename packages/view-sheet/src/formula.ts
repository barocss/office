import type {SheetUnit} from "@doc-office/workspace-core";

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
    | {type: "ident"; value: string}
    | {type: "op"; value: string}
    | {type: "lparen"}
    | {type: "rparen"}
    | {type: "comma"}
    | {type: "colon"};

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
        if (ch === '"') {
            let s = "";
            i++;
            while (i < expr.length && expr[i] !== '"') {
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
            while (i < expr.length && /[A-Za-z0-9_$]/.test(expr[i])) id += expr[i++];
            tokens.push({type: "ident", value: id});
            continue;
        }
        const two = expr.slice(i, i + 2);
        if (two === ">=" || two === "<=" || two === "!=" || two === "<>") {
            tokens.push({type: "op", value: two});
            i += 2;
            continue;
        }
        if ("+-*/=<>&^".includes(ch)) {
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
    constructor(code: "#CYCLE!" | "#DIV/0!" | "#REF!" | "#NAME?" | "#VALUE!" | "#ERROR!") {
        super(code);
        this.code = code;
    }
}

type AstNode =
    | {kind: "lit"; value: EvalValue}
    | {kind: "ref"; coord: CellCoord}
    | {kind: "range"; start: CellCoord; end: CellCoord}
    | {kind: "unary"; op: "-" | "+"; arg: AstNode}
    | {kind: "binary"; op: string; left: AstNode; right: AstNode}
    | {kind: "call"; fn: string; args: AstNode[]};

class Parser {
    private readonly tokens: Token[];
    private pos = 0;

    constructor(tokens: Token[]) {
        this.tokens = tokens;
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
        return this.parsePrimary();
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
        if (t.type === "ident") {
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
}

function toNumber(v: EvalValue): number {
    if (typeof v === "number") return v;
    if (typeof v === "boolean") return v ? 1 : 0;
    if (v === null || v === "") return 0;
    const n = Number(v);
    if (!Number.isFinite(n)) throw new FormulaError("#VALUE!");
    return n;
}

/**
 * Safe, deterministic AST-based spreadsheet formula evaluator over SheetUnit (NO eval()).
 * Supports SUM, AVERAGE, MIN, MAX, COUNT, IF, arithmetic, comparisons, ranges, and cycle detection.
 */
export class SafeFormulaEvaluator {
    private readonly unit: SheetUnit;
    private readonly cache = new Map<string, EvalValue>();
    private readonly visiting = new Set<string>();

    constructor(unit: SheetUnit) {
        this.unit = unit;
    }

    evaluateCell(row: number, col: number): EvalValue {
        const key = cellKey(row, col);
        if (this.cache.has(key)) return this.cache.get(key)!;
        if (this.visiting.has(key)) return "#CYCLE!";

        if (row < 0 || col < 0 || row >= this.unit.rows || col >= this.unit.columns) {
            return "#REF!";
        }

        this.visiting.add(key);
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
            this.visiting.delete(key);
        }
    }

    evalExpression(expr: string): EvalValue {
        try {
            const ast = new Parser(tokenize(expr)).parse();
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
                        vals.push(this.evaluateCell(r, c));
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
                return op === "=" ? strVal === rhsRaw : strVal !== rhsRaw;
            }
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
                        const v = this.evaluateCell(r, c);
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
                const v = this.evaluateCell(node.coord.row, node.coord.col);
                if (typeof v === "string" && v.startsWith("#")) throw new FormulaError(v as "#ERROR!");
                return v;
            }
            case "range":
                throw new FormulaError("#VALUE!");
            case "unary": {
                const v = toNumber(this.evalNode(node.arg));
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
                    case "=": return l === r;
                    case "!=":
                    case "<>": return l !== r;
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
                            const keyVal = this.evaluateCell(r, c0);
                            if (String(keyVal ?? "").toLowerCase() === String(lookup ?? "").toLowerCase()) {
                                return this.evaluateCell(r, c0 + colIdx - 1);
                            }
                        }
                        throw new FormulaError("#VALUE!");
                    }
                    default:
                        throw new FormulaError("#NAME?");
                }
            }
        }
    }
}

export function evaluateSheetCell(unit: SheetUnit, row: number, col: number): EvalValue {
    return new SafeFormulaEvaluator(unit).evaluateCell(row, col);
}
