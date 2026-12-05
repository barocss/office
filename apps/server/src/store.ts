import fs from "node:fs";
import path from "node:path";
import {DocHub, createDataHub} from "@barocss/doc-sync/server";
import type {Schema} from "@barocss/doc-sync";
import type {Envelope} from "@barocss/doc-sync/sync";
import {
    OFFICE_API_SPEC_SCHEMA,
    OFFICE_API_SPEC_SCHEMA_VERSION,
    OFFICE_BOARD_SCHEMA,
    OFFICE_BOARD_SCHEMA_VERSION,
    OFFICE_DASHBOARD_SCHEMA,
    OFFICE_DASHBOARD_SCHEMA_VERSION,
    OFFICE_DATABASE_SCHEMA,
    OFFICE_DATABASE_SCHEMA_VERSION,
    OFFICE_DESIGN_SCHEMA,
    OFFICE_DESIGN_SCHEMA_VERSION,
    OFFICE_DIAGRAM_SCHEMA,
    OFFICE_DIAGRAM_SCHEMA_VERSION,
    OFFICE_DOC_SCHEMA,
    OFFICE_DOC_SCHEMA_VERSION,
    OFFICE_FLAGS_SCHEMA,
    OFFICE_FLAGS_SCHEMA_VERSION,
    OFFICE_FORM_SCHEMA,
    OFFICE_FORM_SCHEMA_VERSION,
    OFFICE_ISSUE_SCHEMA,
    OFFICE_ISSUE_SCHEMA_VERSION,
    OFFICE_NOTEBOOK_SCHEMA,
    OFFICE_NOTEBOOK_SCHEMA_VERSION,
    OFFICE_SCHEDULE_SCHEMA,
    OFFICE_SCHEDULE_SCHEMA_VERSION,
    OFFICE_SLIDE_SCHEMA,
    OFFICE_SLIDE_SCHEMA_VERSION,
    OFFICE_SPEC_SCHEMA,
    OFFICE_SPEC_SCHEMA_VERSION,
    OFFICE_TIMELINE_SCHEMA,
    OFFICE_TIMELINE_SCHEMA_VERSION,
    OFFICE_WORKFLOW_SCHEMA,
    OFFICE_WORKFLOW_SCHEMA_VERSION,
    WORKSPACE_META_SCHEMA,
    WORKSPACE_META_SCHEMA_VERSION,
} from "@barocss/office-schemas";
import type {SqliteWorkspaceStore, StoreBackendOptions} from "./sqlite-store.ts";

const SCHEMA_BY_VERSION = new Map<string, Schema>([
    [OFFICE_DOC_SCHEMA_VERSION, OFFICE_DOC_SCHEMA],
    [OFFICE_SLIDE_SCHEMA_VERSION, OFFICE_SLIDE_SCHEMA],
    [OFFICE_BOARD_SCHEMA_VERSION, OFFICE_BOARD_SCHEMA],
    [OFFICE_FORM_SCHEMA_VERSION, OFFICE_FORM_SCHEMA],
    [OFFICE_DATABASE_SCHEMA_VERSION, OFFICE_DATABASE_SCHEMA],
    [OFFICE_NOTEBOOK_SCHEMA_VERSION, OFFICE_NOTEBOOK_SCHEMA],
    [OFFICE_SPEC_SCHEMA_VERSION, OFFICE_SPEC_SCHEMA],
    [OFFICE_WORKFLOW_SCHEMA_VERSION, OFFICE_WORKFLOW_SCHEMA],
    [OFFICE_FLAGS_SCHEMA_VERSION, OFFICE_FLAGS_SCHEMA],
    [OFFICE_API_SPEC_SCHEMA_VERSION, OFFICE_API_SPEC_SCHEMA],
    [OFFICE_TIMELINE_SCHEMA_VERSION, OFFICE_TIMELINE_SCHEMA],
    [OFFICE_DIAGRAM_SCHEMA_VERSION, OFFICE_DIAGRAM_SCHEMA],
    [OFFICE_DASHBOARD_SCHEMA_VERSION, OFFICE_DASHBOARD_SCHEMA],
    [OFFICE_DESIGN_SCHEMA_VERSION, OFFICE_DESIGN_SCHEMA],
    [OFFICE_ISSUE_SCHEMA_VERSION, OFFICE_ISSUE_SCHEMA],
    [OFFICE_SCHEDULE_SCHEMA_VERSION, OFFICE_SCHEDULE_SCHEMA],
    [WORKSPACE_META_SCHEMA_VERSION, WORKSPACE_META_SCHEMA],
]);

export function resolveSchemaByVersion(version: string | null | undefined, docId: string): Schema {
    if (version && SCHEMA_BY_VERSION.has(version)) {
        return SCHEMA_BY_VERSION.get(version)!;
    }
    if (docId === "__workspace_meta__") return WORKSPACE_META_SCHEMA;
    if (docId.startsWith("slide-")) return OFFICE_SLIDE_SCHEMA;
    if (docId.startsWith("board-")) return OFFICE_BOARD_SCHEMA;
    if (docId.startsWith("form-")) return OFFICE_FORM_SCHEMA;
    if (docId.startsWith("db-") || docId.startsWith("database-")) return OFFICE_DATABASE_SCHEMA;
    if (docId.startsWith("nb-") || docId.startsWith("notebook-")) return OFFICE_NOTEBOOK_SCHEMA;
    if (docId.startsWith("spec-")) return OFFICE_SPEC_SCHEMA;
    if (docId.startsWith("wf-") || docId.startsWith("workflow-")) return OFFICE_WORKFLOW_SCHEMA;
    if (docId.startsWith("flags-") || docId.startsWith("flag-")) return OFFICE_FLAGS_SCHEMA;
    if (docId.startsWith("api-")) return OFFICE_API_SPEC_SCHEMA;
    if (docId.startsWith("tl-") || docId.startsWith("timeline-")) return OFFICE_TIMELINE_SCHEMA;
    if (docId.startsWith("diag-") || docId.startsWith("diagram-")) return OFFICE_DIAGRAM_SCHEMA;
    if (docId.startsWith("dash-") || docId.startsWith("dashboard-")) return OFFICE_DASHBOARD_SCHEMA;
    if (docId.startsWith("des-") || docId.startsWith("design-")) return OFFICE_DESIGN_SCHEMA;
    if (docId.startsWith("iss-") || docId.startsWith("issue-")) return OFFICE_ISSUE_SCHEMA;
    if (docId.startsWith("sch-") || docId.startsWith("schedule-")) return OFFICE_SCHEDULE_SCHEMA;
    return OFFICE_DOC_SCHEMA;
}

function safeFileName(docId: string): string {
    return docId.replace(/[^a-zA-Z0-9._-]/g, "_");
}

/**
 * Append-only JSONL or atomic SQLite hub store: persists every accepted Envelope and replays on restart.
 */
export class DurableHubStore {
    private readonly dir: string | null;
    private readonly sqliteStore: SqliteWorkspaceStore | null;
    private readonly workspaceId: string;
    private readonly hubs = new Map<string, DocHub>();

    constructor(dir: string | null = null, options: StoreBackendOptions = {}) {
        this.sqliteStore = options.sqliteStore ?? null;
        this.workspaceId = options.workspaceId ?? "default";
        this.dir = this.sqliteStore ? null : dir;
        if (this.dir) fs.mkdirSync(this.dir, {recursive: true});
    }

    getOrCreate(docId: string, requestedSchemaVersion?: string | null): DocHub {
        const existing = this.hubs.get(docId);
        if (existing) return existing;

        const schema = resolveSchemaByVersion(requestedSchemaVersion, docId);
        const hub = schema === WORKSPACE_META_SCHEMA
            ? createDataHub({generation: `gen-${docId}`})
            : new DocHub({schema, generation: `gen-${docId}`});

        if (this.sqliteStore) {
            const saved = this.sqliteStore.getBlob<Envelope[]>(this.workspaceId, "docs", docId) ?? [];
            const envelopes: Envelope[] = [];
            for (const envelope of saved) {
                if (envelope.change) {
                    hub.submit(envelope.change);
                } else if (envelope.gc !== undefined) {
                    hub.replayGc(envelope.gc);
                }
                envelopes.push(envelope);
            }
            const sqlite = this.sqliteStore;
            const wsId = this.workspaceId;
            hub.onAppend = envelope => {
                envelopes.push(envelope);
                sqlite.setBlob(wsId, "docs", docId, envelopes);
            };
        } else {
            const file = this.dir ? path.join(this.dir, `${safeFileName(docId)}.jsonl`) : null;
            if (file && fs.existsSync(file)) {
                const lines = fs.readFileSync(file, "utf8").split("\n").filter(Boolean);
                for (const line of lines) {
                    const envelope = JSON.parse(line) as Envelope;
                    if (envelope.change) {
                        hub.submit(envelope.change);
                    } else if (envelope.gc !== undefined) {
                        hub.replayGc(envelope.gc);
                    }
                }
            }

            if (file) {
                hub.onAppend = envelope => {
                    fs.appendFileSync(file, `${JSON.stringify(envelope)}\n`, "utf8");
                };
            }
        }

        this.hubs.set(docId, hub);
        return hub;
    }

    listDocIds(): string[] {
        const ids = new Set<string>(this.hubs.keys());
        if (this.sqliteStore) {
            for (const key of this.sqliteStore.listBlobKeys(this.workspaceId, "docs")) {
                ids.add(key);
            }
        } else if (this.dir && fs.existsSync(this.dir)) {
            for (const entry of fs.readdirSync(this.dir)) {
                if (entry.endsWith(".jsonl") && !entry.startsWith("sheet_")) {
                    ids.add(entry.slice(0, -".jsonl".length));
                }
            }
        }
        return [...ids].sort();
    }
}

export {DurableHubStore as DurableDocStore};
