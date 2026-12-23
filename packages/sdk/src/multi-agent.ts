import type {NodeJSON, SparseCellPatch} from "@barocss/doc-sync";
import {DocUnit, SheetUnit, Workspace} from "@barocss/office-core";
import {colIndexToLabel, parseCellRef} from "@barocss/office-sheet";

export interface RegionLease {
    leaseId: string;
    unitId: string;
    scope: string;
    actor: string;
    color: string;
    intent: string;
    acquiredAt: string;
    expiresAt: string;
}

export interface ClaimLeaseInput {
    unitId: string;
    scope: string;
    actor: string;
    intent: string;
    ttlMs?: number;
    color?: string;
}

export type ClaimLeaseResult =
    | {ok: true; lease: RegionLease}
    | {ok: false; conflict: RegionLease; message: string};

export interface CommentReply {
    id: string;
    author: string;
    body: string;
    createdAt: string;
}

export interface CollabComment {
    id: string;
    unitId: string;
    target: string;
    author: string;
    body: string;
    mentions: string[];
    status: "open" | "resolved";
    createdAt: string;
    resolvedBy?: string;
    resolvedAt?: string;
    replies: CommentReply[];
}

export interface SheetCellRollbackEntry {
    row: number;
    col: number;
    before: SparseCellPatch;
}

export type AgentRollbackPayload =
    | {kind: "sheet"; cells: SheetCellRollbackEntry[]}
    | {kind: "doc-append"; insertedTexts: string[]};

export interface AgentEditRecord {
    id: string;
    unitId: string;
    actor: string;
    color: string;
    scope: string;
    intent: string;
    summary: string;
    timestamp: string;
    rolledBack?: boolean;
    rollbackPayload?: AgentRollbackPayload;
}

export interface CollabSnapshot {
    leases: RegionLease[];
    comments: CollabComment[];
    audit: AgentEditRecord[];
}

export class LeaseConflictError extends Error {
    readonly conflict: RegionLease;

    constructor(conflict: RegionLease, requestedScope: string, requestedActor: string) {
        super(
            `Region conflict on ${conflict.unitId}: "${requestedScope}" requested by "${requestedActor}" overlaps "${conflict.scope}" held by "${conflict.actor}" (${conflict.intent})`,
        );
        this.name = "LeaseConflictError";
        this.conflict = conflict;
    }
}

interface ParsedRange {
    r0: number;
    r1: number;
    c0: number;
    c1: number;
}

function parseRangeScope(scope: string): ParsedRange | null {
    const m = /^range:([A-Za-z]+[0-9]+)(?::([A-Za-z]+[0-9]+))?$/i.exec(scope.trim());
    if (!m) return null;
    try {
        const a = parseCellRef(m[1].toUpperCase());
        const b = m[2] ? parseCellRef(m[2].toUpperCase()) : a;
        if (!a || !b) return null;
        return {
            r0: Math.min(a.row, b.row),
            r1: Math.max(a.row, b.row),
            c0: Math.min(a.col, b.col),
            c1: Math.max(a.col, b.col),
        };
    } catch {
        return null;
    }
}

function parseBlockScope(scope: string): {start: number; end: number} | null {
    const m = /^block:([0-9]+)(?:-([0-9]+))?$/i.exec(scope.trim());
    if (!m) return null;
    const a = Number(m[1]);
    const b = m[2] !== undefined ? Number(m[2]) : a;
    return {start: Math.min(a, b), end: Math.max(a, b)};
}

/**
 * Semantic scope overlap predicate for Docs (`section:N`, `block:A-B`),
 * Sheets (`range:A1:C5`), Slides (`slide:N`), and `all`.
 */
export function scopesOverlap(scopeA: string, scopeB: string): boolean {
    const a = scopeA.trim().toLowerCase();
    const b = scopeB.trim().toLowerCase();
    if (!a || !b) return false;
    if (a === "all" || b === "all") return true;
    if (a === b) return true;

    const rA = parseRangeScope(a);
    const rB = parseRangeScope(b);
    if (rA && rB) {
        return rA.r0 <= rB.r1 && rB.r0 <= rA.r1 && rA.c0 <= rB.c1 && rB.c0 <= rA.c1;
    }

    const bA = parseBlockScope(a);
    const bB = parseBlockScope(b);
    if (bA && bB) {
        return bA.start <= bB.end && bB.start <= bA.end;
    }

    return false;
}

const AGENT_COLORS = ["#2563eb", "#059669", "#7c3aed", "#d97706", "#db2777", "#0891b2"];

function colorForActor(actor: string): string {
    let hash = 0;
    for (let i = 0; i < actor.length; i++) hash = (hash * 31 + actor.charCodeAt(i)) >>> 0;
    return AGENT_COLORS[hash % AGENT_COLORS.length];
}

function extractMentions(text: string): string[] {
    const set = new Set<string>();
    const re = /@([a-zA-Z0-9_-]+)/g;
    let m: RegExpExecArray | null;
    while ((m = re.exec(text)) !== null) {
        set.add(m[1]);
    }
    return [...set];
}

function extractBlockPlainText(node: NodeJSON): string {
    const parts: string[] = [];
    const visit = (n: NodeJSON) => {
        if (Array.isArray(n.runs)) {
            for (const r of n.runs) {
                if ("text" in r && typeof r.text === "string") parts.push(r.text);
            }
        }
        if (Array.isArray(n.children)) {
            for (const c of n.children) visit(c);
        }
    };
    visit(node);
    return parts.join("").trim();
}

function captureSheetSnapshot(sheet: SheetUnit): Map<string, {row: number; col: number; patch: SparseCellPatch; serialized: string}> {
    const out = new Map<string, {row: number; col: number; patch: SparseCellPatch; serialized: string}>();
    const entries = sheet.readRange({row: 0, column: 0, rowCount: sheet.rows, columnCount: sheet.columns, limit: 50_000});
    for (const e of entries) {
        const patch: SparseCellPatch = {...e.cell};
        out.set(`${e.row}:${e.column}`, {row: e.row, col: e.column, patch, serialized: JSON.stringify(patch)});
    }
    return out;
}

const COLLAB_STORE_KEY = Symbol.for("barocss.office.collab.store.v1");

function getCollabStoreMap(): WeakMap<Workspace, CollabSnapshot> {
    const g = globalThis as unknown as Record<symbol, WeakMap<Workspace, CollabSnapshot> | undefined>;
    if (!g[COLLAB_STORE_KEY]) {
        g[COLLAB_STORE_KEY] = new WeakMap<Workspace, CollabSnapshot>();
    }
    return g[COLLAB_STORE_KEY]!;
}

function getStore(workspace: Workspace): CollabSnapshot {
    const map = getCollabStoreMap();
    let state = map.get(workspace);
    if (!state) {
        state = {leases: [], comments: [], audit: []};
        map.set(workspace, state);
    }
    return state;
}

/**
 * Multi-Agent Coordination Engine attached to a Workspace:
 * - Semantic Region Leases (soft locks with TTL & 2D/block overlap detection)
 * - Inline @agent Handoff Comment Threads
 * - Per-Agent Attribution Log & Selective Rollback (preserving other actors' work)
 */
export class MultiAgentCoordinator {
    readonly workspace: Workspace;

    constructor(workspace: Workspace) {
        this.workspace = workspace;
    }

    private pruneExpiredLeases(): void {
        const state = getStore(this.workspace);
        const now = Date.now();
        state.leases = state.leases.filter(l => Date.parse(l.expiresAt) > now);
    }

    claimLease(input: ClaimLeaseInput): ClaimLeaseResult {
        this.pruneExpiredLeases();
        const state = getStore(this.workspace);
        const scope = input.scope.trim() || "all";
        const ttlMs = Math.max(1000, input.ttlMs ?? 60_000);

        for (const existing of state.leases) {
            if (existing.unitId !== input.unitId) continue;
            if (existing.actor === input.actor) continue;
            if (scopesOverlap(existing.scope, scope)) {
                return {
                    ok: false,
                    conflict: existing,
                    message: `Scope "${scope}" overlaps active lease "${existing.scope}" held by "${existing.actor}" (${existing.intent})`,
                };
            }
        }

        // Renew if same actor already holds the exact scope
        state.leases = state.leases.filter(
            l => !(l.unitId === input.unitId && l.actor === input.actor && l.scope.toLowerCase() === scope.toLowerCase()),
        );

        const now = Date.now();
        const lease: RegionLease = {
            leaseId: `lease-${now.toString(36)}-${Math.random().toString(36).slice(2, 6)}`,
            unitId: input.unitId,
            scope,
            actor: input.actor,
            color: input.color ?? colorForActor(input.actor),
            intent: input.intent,
            acquiredAt: new Date(now).toISOString(),
            expiresAt: new Date(now + ttlMs).toISOString(),
        };
        state.leases.push(lease);
        return {ok: true, lease};
    }

    releaseLease(match: string | {unitId: string; actor: string; scope?: string}): number {
        this.pruneExpiredLeases();
        const state = getStore(this.workspace);
        const before = state.leases.length;
        if (typeof match === "string") {
            state.leases = state.leases.filter(l => l.leaseId !== match);
        } else {
            state.leases = state.leases.filter(
                l =>
                    !(
                        l.unitId === match.unitId &&
                        l.actor === match.actor &&
                        (!match.scope || l.scope.toLowerCase() === match.scope.toLowerCase())
                    ),
            );
        }
        return before - state.leases.length;
    }

    listLeases(unitId?: string): RegionLease[] {
        this.pruneExpiredLeases();
        const state = getStore(this.workspace);
        return unitId ? state.leases.filter(l => l.unitId === unitId) : [...state.leases];
    }

    addComment(input: {unitId: string; target: string; author: string; body: string}): CollabComment {
        const state = getStore(this.workspace);
        const comment: CollabComment = {
            id: `cmt-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 6)}`,
            unitId: input.unitId,
            target: input.target,
            author: input.author,
            body: input.body,
            mentions: extractMentions(input.body),
            status: "open",
            createdAt: new Date().toISOString(),
            replies: [],
        };
        state.comments.unshift(comment);
        return comment;
    }

    replyComment(commentId: string, input: {author: string; body: string}): CollabComment {
        const state = getStore(this.workspace);
        const found = state.comments.find(c => c.id === commentId);
        if (!found) throw new Error(`Unknown comment: ${commentId}`);
        found.replies.push({
            id: `rep-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 5)}`,
            author: input.author,
            body: input.body,
            createdAt: new Date().toISOString(),
        });
        for (const m of extractMentions(input.body)) {
            if (!found.mentions.includes(m)) found.mentions.push(m);
        }
        return found;
    }

    resolveComment(commentId: string, resolvedBy: string): CollabComment {
        const state = getStore(this.workspace);
        const found = state.comments.find(c => c.id === commentId);
        if (!found) throw new Error(`Unknown comment: ${commentId}`);
        found.status = "resolved";
        found.resolvedBy = resolvedBy;
        found.resolvedAt = new Date().toISOString();
        return found;
    }

    listComments(filter: {unitId?: string; status?: "open" | "resolved"; mention?: string} = {}): CollabComment[] {
        const state = getStore(this.workspace);
        return state.comments.filter(c => {
            if (filter.unitId && c.unitId !== filter.unitId) return false;
            if (filter.status && c.status !== filter.status) return false;
            if (filter.mention && !c.mentions.includes(filter.mention)) return false;
            return true;
        });
    }

    /**
     * Executes an agent edit inside a leased semantic scope, records attribution,
     * and captures targeted rollback metadata so this single agent's edit can be
     * selectively undone without reverting other agents' or humans' edits.
     */
    runAsAgent<T>(
        options: {
            unitId: string;
            actor: string;
            scope: string;
            intent: string;
            color?: string;
            ttlMs?: number;
            autoRelease?: boolean;
        },
        fn: () => T,
    ): {result: T; record: AgentEditRecord; lease: RegionLease} {
        const claim = this.claimLease({
            unitId: options.unitId,
            scope: options.scope,
            actor: options.actor,
            intent: options.intent,
            color: options.color,
            ttlMs: options.ttlMs,
        });
        if (!claim.ok) {
            throw new LeaseConflictError(claim.conflict, options.scope, options.actor);
        }

        const unit = this.workspace.openUnit(options.unitId);
        const beforeSheet = unit instanceof SheetUnit ? captureSheetSnapshot(unit) : null;
        const beforeDocTexts =
            unit instanceof DocUnit && unit.kind === "doc"
                ? (unit.readModel().children ?? []).map(extractBlockPlainText)
                : null;

        try {
            const result = fn();

            let summary = options.intent;
            let rollbackPayload: AgentRollbackPayload | undefined;

            if (unit instanceof SheetUnit && beforeSheet) {
                const afterSheet = captureSheetSnapshot(unit);
                const changedCells: SheetCellRollbackEntry[] = [];
                const changedRefs: string[] = [];
                for (const [key, afterEntry] of afterSheet.entries()) {
                    const prev = beforeSheet.get(key);
                    if (!prev || prev.serialized !== afterEntry.serialized) {
                        changedCells.push({
                            row: afterEntry.row,
                            col: afterEntry.col,
                            before: prev
                                ? {
                                      ...prev.patch,
                                      updatedBy: typeof prev.patch.updatedBy === "string" ? prev.patch.updatedBy : "",
                                      provenance: typeof prev.patch.provenance === "string" ? prev.patch.provenance : "",
                                  }
                                : {
                                      value: null,
                                      formula: "",
                                      fill: "",
                                      textColor: "",
                                      bold: false,
                                      italic: false,
                                      border: "",
                                      updatedBy: "",
                                      provenance: "",
                                  },
                        });
                        // Stamp CRDT cell-level AI provenance (v1.4.0)
                        unit.setCell(afterEntry.row, afterEntry.col, {
                            updatedBy: options.actor,
                            provenance: options.intent,
                        });
                        changedRefs.push(`${colIndexToLabel(afterEntry.col)}${afterEntry.row + 1}`);
                    }
                }
                for (const [key, prev] of beforeSheet.entries()) {
                    if (!afterSheet.has(key)) {
                        changedCells.push({row: prev.row, col: prev.col, before: prev.patch});
                        changedRefs.push(`${colIndexToLabel(prev.col)}${prev.row + 1}`);
                    }
                }
                if (changedCells.length > 0) {
                    rollbackPayload = {kind: "sheet", cells: changedCells};
                    summary = `${options.intent} (${changedRefs.slice(0, 4).join(", ")}${changedRefs.length > 4 ? ` 외 ${changedRefs.length - 4}셀` : ""})`;
                }
            } else if (unit instanceof DocUnit && unit.kind === "doc" && beforeDocTexts) {
                const afterTexts = (unit.readModel().children ?? []).map(extractBlockPlainText);
                const beforeCounts = new Map<string, number>();
                for (const t of beforeDocTexts) beforeCounts.set(t, (beforeCounts.get(t) ?? 0) + 1);
                const insertedTexts: string[] = [];
                for (const t of afterTexts) {
                    const left = beforeCounts.get(t) ?? 0;
                    if (left > 0) {
                        beforeCounts.set(t, left - 1);
                    } else if (t) {
                        insertedTexts.push(t);
                    }
                }
                if (insertedTexts.length > 0) {
                    rollbackPayload = {kind: "doc-append", insertedTexts};
                    summary = `${options.intent} (+${insertedTexts.length}블록)`;
                }
            }

            const record: AgentEditRecord = {
                id: `edit-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 6)}`,
                unitId: options.unitId,
                actor: options.actor,
                color: claim.lease.color,
                scope: claim.lease.scope,
                intent: options.intent,
                summary,
                timestamp: new Date().toISOString(),
                rollbackPayload,
            };
            getStore(this.workspace).audit.unshift(record);

            if (options.autoRelease !== false) {
                this.releaseLease(claim.lease.leaseId);
            }
            return {result, record, lease: claim.lease};
        } catch (err) {
            if (options.autoRelease !== false) {
                this.releaseLease(claim.lease.leaseId);
            }
            throw err;
        }
    }

    listAudit(filter: {unitId?: string; actor?: string} = {}): AgentEditRecord[] {
        const state = getStore(this.workspace);
        return state.audit.filter(rec => {
            if (filter.unitId && rec.unitId !== filter.unitId) return false;
            if (filter.actor && rec.actor !== filter.actor) return false;
            return true;
        });
    }

    /**
     * Selectively reverts ONLY the targeted agent's edit without disturbing
     * concurrent edits performed by humans or other agents.
     */
    rollbackEdit(editId: string): {ok: boolean; revertedCount: number; record?: AgentEditRecord} {
        const state = getStore(this.workspace);
        const rec = state.audit.find(a => a.id === editId);
        if (!rec || rec.rolledBack || !rec.rollbackPayload) {
            return {ok: false, revertedCount: 0};
        }

        const unit = this.workspace.openUnit(rec.unitId);
        let revertedCount = 0;

        if (rec.rollbackPayload.kind === "sheet" && unit instanceof SheetUnit) {
            for (const c of rec.rollbackPayload.cells) {
                unit.setCell(c.row, c.col, {...c.before});
                revertedCount++;
            }
        } else if (rec.rollbackPayload.kind === "doc-append" && unit instanceof DocUnit) {
            const toRemove = new Map<string, number>();
            for (const t of rec.rollbackPayload.insertedTexts) {
                toRemove.set(t, (toRemove.get(t) ?? 0) + 1);
            }
            const children = unit.readModel().children ?? [];
            const deleteIndices: number[] = [];
            for (let i = children.length - 1; i >= 0; i--) {
                const txt = extractBlockPlainText(children[i]);
                const need = toRemove.get(txt) ?? 0;
                if (need > 0 && children.length - deleteIndices.length > 1) {
                    deleteIndices.push(i);
                    toRemove.set(txt, need - 1);
                }
            }
            if (deleteIndices.length > 0) {
                unit.edit(deleteIndices.map(idx => ({op: "delete" as const, at: [idx], count: 1})));
                revertedCount = deleteIndices.length;
            }
        }

        rec.rolledBack = true;
        return {ok: revertedCount > 0, revertedCount, record: rec};
    }

    exportSnapshot(): CollabSnapshot {
        this.pruneExpiredLeases();
        return structuredClone(getStore(this.workspace));
    }

    importSnapshot(snapshot: CollabSnapshot): void {
        getCollabStoreMap().set(this.workspace, structuredClone(snapshot));
    }
}
