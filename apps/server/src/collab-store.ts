import fs from "node:fs";
import path from "node:path";
import {Workspace} from "@barocss/office-core";
import {MultiAgentCoordinator} from "@barocss/office-sdk";
import type {ClaimLeaseInput, ClaimLeaseResult, CollabComment, CollabSnapshot, RegionLease} from "@barocss/office-sdk";
import type {SqliteWorkspaceStore, StoreBackendOptions} from "./sqlite-store.ts";

/**
 * Durable multi-process Multi-Agent Coordination store for apps/server.
 * Shares Semantic Region Leases, @agent Handoff Comment threads, and Audit Log
 * across HTTP clients, SSE browser tabs, and HTTP MCP agents.
 */
export class DurableCollabStore {
    private readonly filePath: string | null;
    private readonly sqliteStore: SqliteWorkspaceStore | null;
    private readonly workspaceId: string;
    private readonly ws: Workspace;
    readonly coordinator: MultiAgentCoordinator;
    private readonly listeners = new Set<(snapshot: CollabSnapshot) => void>();

    constructor(dataDir: string | null = null, options: StoreBackendOptions = {}) {
        this.ws = new Workspace({actor: "server-collab"});
        this.coordinator = new MultiAgentCoordinator(this.ws);
        this.sqliteStore = options.sqliteStore ?? null;
        this.workspaceId = options.workspaceId ?? "default";

        if (this.sqliteStore) {
            this.filePath = null;
            try {
                const parsed = this.sqliteStore.getBlob<CollabSnapshot>(this.workspaceId, "collab", "state");
                if (parsed && Array.isArray(parsed.leases) && Array.isArray(parsed.comments)) {
                    this.coordinator.importSnapshot(parsed);
                }
            } catch {
                // Ignore malformed snapshot on startup
            }
        } else if (dataDir) {
            fs.mkdirSync(dataDir, {recursive: true});
            this.filePath = path.join(dataDir, "collab-state.json");
            if (fs.existsSync(this.filePath)) {
                try {
                    const parsed = JSON.parse(fs.readFileSync(this.filePath, "utf8")) as CollabSnapshot;
                    if (parsed && Array.isArray(parsed.leases) && Array.isArray(parsed.comments)) {
                        this.coordinator.importSnapshot(parsed);
                    }
                } catch {
                    // Ignore malformed snapshot on startup
                }
            }
        } else {
            this.filePath = null;
        }
    }

    private persistAndNotify(): void {
        const snap = this.coordinator.exportSnapshot();
        if (this.sqliteStore) {
            this.sqliteStore.setBlob(this.workspaceId, "collab", "state", snap);
        } else if (this.filePath) {
            fs.writeFileSync(this.filePath, JSON.stringify(snap, null, 2), "utf8");
        }
        for (const fn of this.listeners) fn(snap);
    }

    subscribe(fn: (snapshot: CollabSnapshot) => void): () => void {
        this.listeners.add(fn);
        return () => this.listeners.delete(fn);
    }

    snapshot(): CollabSnapshot {
        return this.coordinator.exportSnapshot();
    }

    claimLease(input: ClaimLeaseInput): ClaimLeaseResult {
        const res = this.coordinator.claimLease(input);
        if (res.ok) this.persistAndNotify();
        return res;
    }

    releaseLease(match: string | {unitId: string; actor: string; scope?: string}): number {
        const n = this.coordinator.releaseLease(match);
        if (n > 0) this.persistAndNotify();
        return n;
    }

    listLeases(unitId?: string): RegionLease[] {
        return this.coordinator.listLeases(unitId);
    }

    addComment(input: {unitId: string; target: string; author: string; body: string}): CollabComment {
        const c = this.coordinator.addComment(input);
        this.persistAndNotify();
        return c;
    }

    replyComment(commentId: string, input: {author: string; body: string}): CollabComment {
        const c = this.coordinator.replyComment(commentId, input);
        this.persistAndNotify();
        return c;
    }

    resolveComment(commentId: string, resolvedBy: string): CollabComment {
        const c = this.coordinator.resolveComment(commentId, resolvedBy);
        this.persistAndNotify();
        return c;
    }

    listComments(filter: {unitId?: string; status?: "open" | "resolved"; mention?: string} = {}): CollabComment[] {
        return this.coordinator.listComments(filter);
    }
}
