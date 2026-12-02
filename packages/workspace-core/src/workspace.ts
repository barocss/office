import {Client} from "@barocss/doc-sync";
import type {EditOp, Op, SparseCellPatch} from "@barocss/doc-sync";
import type {SharedMap} from "@barocss/doc-sync/data";
import {
    WORKSPACE_META_SCHEMA,
    schemaVersionForUnitKind,
    treeSchemaForUnitKind,
} from "@barocss/office-schemas";
import type {
    OfficeUnitKind,
    OfficeUnitMeta,
    ProjectRecord,
    ProjectStatus,
    UnitClassification,
    WorkspaceAuditAction,
    WorkspaceAuditEntry,
    WorkspaceProfile,
} from "@barocss/office-schemas";
import {CommandBus} from "./commands.js";
import type {CommandContext} from "./commands.js";
import {MemoryStorageAdapter} from "./storage.js";
import type {StorageAdapter} from "./storage.js";
import type {SyncHubProvider} from "./transport.js";
import {DocUnit, SheetUnit} from "./unit.js";
import type {OfficeUnit} from "./unit.js";

const META_STORAGE_KEY = "workspace:meta";
const META_UNIT_ID = "__workspace_meta__";
const unitStorageKey = (unitId: string) => `unit:${unitId}`;

export interface WorkspaceOptions {
    actor: string;
    storage?: StorageAdapter;
    hubProvider?: SyncHubProvider;
    restoredMetaState?: unknown;
}

export interface CreateUnitInput {
    id?: string;
    kind: OfficeUnitKind;
    title: string;
    folderId?: string | null;
    teamspaceId?: string | null;
    classification?: UnitClassification;
}

export interface CreateProjectInput {
    id?: string;
    key?: string;
    name: string;
    description?: string;
    status?: ProjectStatus;
    owner?: string;
    targetRelease?: string;
    color?: string;
    primarySpecId?: string;
    defaultDbUnitId?: string;
    defaultSheetUnitId?: string;
    defaultSlideUnitId?: string;
    defaultBoardUnitId?: string;
    constitution?: string[];
    nonGoals?: string[];
    linkedUnitIds?: string[];
}

/**
 * Isomorphic Workspace Facade (Univer-inspired, built cleanly on @barocss/doc-sync).
 * - Uses Client.data (CRDT SharedMap) for workspace unit registry & metadata.
 * - Supports standalone Local mode (with StorageAdapter) and real-time Sync mode (via SyncHubProvider).
 */
export class Workspace {
    readonly actor: string;
    readonly commands = new CommandBus();
    private readonly storage: StorageAdapter;
    private readonly hubProvider?: SyncHubProvider;
    private readonly metaClient: Client;
    private readonly units = new Map<string, OfficeUnit>();
    private readonly restoredUnitStates = new Map<string, unknown>();

    constructor(options: WorkspaceOptions) {
        this.actor = options.actor;
        this.storage = options.storage ?? new MemoryStorageAdapter();
        this.hubProvider = options.hubProvider;

        if (options.restoredMetaState !== undefined) {
            if (options.hubProvider) {
                throw new Error("Restored local workspace cannot connect directly to sync without handoff");
            }
            this.metaClient = Client.fromState(options.restoredMetaState, {
                schema: WORKSPACE_META_SCHEMA,
            });
        } else {
            const transport = this.hubProvider?.transportFor(
                META_UNIT_ID,
                this.actor,
                WORKSPACE_META_SCHEMA,
            );
            this.metaClient = new Client({
                schema: WORKSPACE_META_SCHEMA,
                actor: this.actor,
                transport,
            });
            if (transport) this.metaClient.connect();
        }

        this.registerBuiltInCommands();
    }

    get mode(): "local" | "sync" {
        return this.metaClient.mode;
    }

    waitUntilMetaReady(timeoutMs = 3000): Promise<void> {
        if (this.metaClient.mode === "local" || this.metaClient.synchronized) {
            return Promise.resolve();
        }
        return new Promise((resolve) => {
            const timer = setTimeout(() => {
                stop();
                resolve();
            }, timeoutMs);
            const stop = this.metaClient.subscribe({
                update: () => {
                    if (this.metaClient.synchronized) {
                        clearTimeout(timer);
                        stop();
                        resolve();
                    }
                },
            });
            if (this.metaClient.synchronized) {
                clearTimeout(timer);
                stop();
                resolve();
            }
        });
    }

    subscribeMeta(listener: () => void): () => void {
        return this.metaClient.subscribe({
            update: () => listener(),
        });
    }

    private unitsMap(): SharedMap {
        const existing = this.metaClient.data.root.get("units");
        if (existing && typeof existing === "object" && "get" in existing && "set" in existing) {
            return existing as SharedMap;
        }
        const created = this.metaClient.data.createMap();
        this.metaClient.data.root.set("units", created);
        return created;
    }

    private projectsMap(): SharedMap {
        const existing = this.metaClient.data.root.get("projects");
        if (existing && typeof existing === "object" && "get" in existing && "set" in existing) {
            return existing as SharedMap;
        }
        const created = this.metaClient.data.createMap();
        this.metaClient.data.root.set("projects", created);
        return created;
    }

    private registerBuiltInCommands(): void {
        this.commands.register<CreateUnitInput, OfficeUnit>("unit.create", input =>
            this.createUnit(input),
        );
        this.commands.register<{unitId: string; title: string}, void>("unit.rename", ({unitId, title}) =>
            this.renameUnit(unitId, title),
        );
        this.commands.register<{unitId: string}, void>("unit.delete", ({unitId}) =>
            this.deleteUnit(unitId),
        );
        this.commands.register<{unitId: string; edits: EditOp[]}, Op[]>(
            "doc.edit",
            ({unitId, edits}) => {
                const unit = this.requireDocUnit(unitId);
                return unit.edit(edits);
            },
        );
        this.commands.register<
            {unitId: string; row: number; column: number; patch: SparseCellPatch},
            void
        >("sheet.setCell", ({unitId, row, column, patch}) => {
            const unit = this.requireSheetUnit(unitId);
            unit.setCell(row, column, patch);
        });
    }

    async executeCommand<P, R>(
        id: string,
        payload: P,
        source: CommandContext["source"] = "user",
    ): Promise<R> {
        return this.commands.execute<P, R>(id, payload, {actor: this.actor, source});
    }

    createUnit(input: CreateUnitInput): OfficeUnit {
        const id = input.id ?? `${input.kind}-${crypto.randomUUID().slice(0, 8)}`;
        if (this.units.has(id) || this.getUnitMeta(id)) {
            throw new Error(`Unit already exists: ${id}`);
        }
        const now = new Date().toISOString();
        const profile = this.getWorkspaceProfile();
        const meta: OfficeUnitMeta = {
            id,
            kind: input.kind,
            title: input.title.trim() || "Untitled",
            folderId: input.folderId ?? null,
            ...(input.teamspaceId !== undefined ? {teamspaceId: input.teamspaceId} : {}),
            classification: input.classification ?? profile?.policy.defaultClassification ?? "internal",
            createdAt: now,
            updatedAt: now,
            schemaVersion: schemaVersionForUnitKind(input.kind),
        };
        this.unitsMap().set(id, JSON.stringify(meta));
        return this.openUnit(id);
    }

    getUnitMeta(unitId: string): OfficeUnitMeta | null {
        const raw = this.unitsMap().get(unitId);
        if (typeof raw !== "string") return null;
        return JSON.parse(raw) as OfficeUnitMeta;
    }

    listUnits(): OfficeUnitMeta[] {
        const map = this.unitsMap();
        const out: OfficeUnitMeta[] = [];
        for (const [, raw] of map.entries()) {
            if (typeof raw === "string") {
                out.push(JSON.parse(raw) as OfficeUnitMeta);
            }
        }
        return out.sort((a, b) => a.createdAt.localeCompare(b.createdAt));
    }

    renameUnit(unitId: string, title: string): void {
        const meta = this.getUnitMeta(unitId);
        if (!meta) throw new Error(`Unknown unit: ${unitId}`);
        const updated: OfficeUnitMeta = {
            ...meta,
            title: title.trim() || meta.title,
            updatedAt: new Date().toISOString(),
        };
        this.unitsMap().set(unitId, JSON.stringify(updated));
    }

    deleteUnit(unitId: string): void {
        const existing = this.units.get(unitId);
        if (existing) {
            if (existing instanceof DocUnit) existing.dispose({discardHistory: true});
            else existing.dispose();
            this.units.delete(unitId);
        }
        this.restoredUnitStates.delete(unitId);
        this.unitsMap().delete(unitId);
    }

    /**
     * Releases an in-memory unit client (and its live transport/SSE stream) without deleting the unit from the workspace.
     * Re-opening via openUnit(unitId) reconnects cleanly to persisted server state.
     */
    closeUnit(unitId: string): void {
        const existing = this.units.get(unitId);
        if (!existing) return;
        try {
            if (existing instanceof DocUnit) existing.dispose({discardHistory: true});
            else existing.dispose();
        } catch {
            // Ignore disposal errors during connection cleanup
        }
        this.units.delete(unitId);
    }

    /**
     * Releases all cached unit clients except an optional active unitId, keeping HTTP/1.1 SSE connections bounded.
     */
    closeOtherUnits(keepUnitId?: string | null): void {
        for (const id of [...this.units.keys()]) {
            if (keepUnitId && id === keepUnitId) continue;
            this.closeUnit(id);
        }
    }

    setUnitFolder(unitId: string, folderId: string | null): void {
        const meta = this.getUnitMeta(unitId);
        if (!meta) throw new Error(`Unknown unit: ${unitId}`);
        const updated: OfficeUnitMeta = {
            ...meta,
            folderId,
            updatedAt: new Date().toISOString(),
        };
        this.unitsMap().set(unitId, JSON.stringify(updated));
    }

    setUnitTeamspace(unitId: string, teamspaceId: string | null): void {
        const meta = this.getUnitMeta(unitId);
        if (!meta) throw new Error(`Unknown unit: ${unitId}`);
        const updated: OfficeUnitMeta = {
            ...meta,
            teamspaceId,
            updatedAt: new Date().toISOString(),
        };
        this.unitsMap().set(unitId, JSON.stringify(updated));
    }

    setUnitClassification(unitId: string, classification: UnitClassification): void {
        const meta = this.getUnitMeta(unitId);
        if (!meta) throw new Error(`Unknown unit: ${unitId}`);
        const updated: OfficeUnitMeta = {
            ...meta,
            classification,
            updatedAt: new Date().toISOString(),
        };
        this.unitsMap().set(unitId, JSON.stringify(updated));
    }

    getWorkspaceProfile(): WorkspaceProfile | null {
        const raw = this.metaClient.data.root.get("workspaceProfile");
        if (typeof raw !== "string") return null;
        try {
            return JSON.parse(raw) as WorkspaceProfile;
        } catch {
            return null;
        }
    }

    setWorkspaceProfile(profile: WorkspaceProfile): WorkspaceProfile {
        const updated: WorkspaceProfile = {
            ...profile,
            updatedAt: new Date().toISOString(),
        };
        this.metaClient.data.root.set("workspaceProfile", JSON.stringify(updated));
        return updated;
    }

    private auditMap(): SharedMap {
        const existing = this.metaClient.data.root.get("auditLogs");
        if (existing && typeof existing === "object" && "get" in existing && "set" in existing) {
            return existing as SharedMap;
        }
        const created = this.metaClient.data.createMap();
        this.metaClient.data.root.set("auditLogs", created);
        return created;
    }

    recordAudit(input: {
        actor?: string;
        actorKind?: "human" | "agent";
        action: WorkspaceAuditAction;
        targetId?: string;
        detail: string;
        outcome?: "allowed" | "blocked";
        workspaceId?: string;
    }): WorkspaceAuditEntry {
        const entry: WorkspaceAuditEntry = {
            id: `aud-${Date.now().toString(36)}-${crypto.randomUUID().slice(0, 6)}`,
            timestamp: new Date().toISOString(),
            workspaceId: input.workspaceId ?? this.getWorkspaceProfile()?.id ?? "default",
            actor: input.actor ?? this.actor,
            actorKind: input.actorKind ?? "human",
            action: input.action,
            ...(input.targetId ? {targetId: input.targetId} : {}),
            detail: input.detail,
            outcome: input.outcome ?? "allowed",
        };
        this.auditMap().set(entry.id, JSON.stringify(entry));
        return entry;
    }

    listAuditLogs(limit = 100): WorkspaceAuditEntry[] {
        const map = this.auditMap();
        const out: WorkspaceAuditEntry[] = [];
        for (const [, raw] of map.entries()) {
            if (typeof raw === "string") {
                try {
                    out.push(JSON.parse(raw) as WorkspaceAuditEntry);
                } catch {
                    // Ignore malformed audit entries
                }
            }
        }
        return out
            .sort((a, b) => b.timestamp.localeCompare(a.timestamp))
            .slice(0, Math.max(1, limit));
    }

    createProject(input: CreateProjectInput): ProjectRecord {
        const slug = input.name
            .toLowerCase()
            .replace(/[^a-z0-9가-힣]+/g, "-")
            .replace(/^-+|-+$/g, "")
            .slice(0, 24);
        const id = input.id?.trim() || `proj-${slug || crypto.randomUUID().slice(0, 6)}`;
        const existing = this.getProject(id);
        if (existing) return existing;
        const count = this.listProjects().length + 1;
        const now = new Date().toISOString();
        const record: ProjectRecord = {
            id,
            key: input.key?.trim() || `PRJ-${String(count).padStart(2, "0")}`,
            name: input.name.trim() || "새 프로젝트",
            description: input.description ?? "",
            status: input.status ?? "planning",
            owner: input.owner ?? "",
            targetRelease: input.targetRelease ?? "",
            color: input.color ?? "#18181b",
            ...(input.primarySpecId ? {primarySpecId: input.primarySpecId} : {}),
            ...(input.defaultDbUnitId ? {defaultDbUnitId: input.defaultDbUnitId} : {}),
            ...(input.defaultSheetUnitId ? {defaultSheetUnitId: input.defaultSheetUnitId} : {}),
            ...(input.defaultSlideUnitId ? {defaultSlideUnitId: input.defaultSlideUnitId} : {}),
            ...(input.defaultBoardUnitId ? {defaultBoardUnitId: input.defaultBoardUnitId} : {}),
            ...(Array.isArray(input.constitution) ? {constitution: input.constitution} : {}),
            ...(Array.isArray(input.nonGoals) ? {nonGoals: input.nonGoals} : {}),
            linkedUnitIds: Array.isArray(input.linkedUnitIds) ? [...new Set(input.linkedUnitIds)] : [],
            createdAt: now,
            updatedAt: now,
        };
        this.projectsMap().set(id, JSON.stringify(record));
        return record;
    }

    getProject(projectId: string): ProjectRecord | null {
        const raw = this.projectsMap().get(projectId);
        if (typeof raw !== "string") return null;
        return JSON.parse(raw) as ProjectRecord;
    }

    listProjects(status?: ProjectStatus): ProjectRecord[] {
        const map = this.projectsMap();
        const out: ProjectRecord[] = [];
        for (const [, raw] of map.entries()) {
            if (typeof raw === "string") {
                const rec = JSON.parse(raw) as ProjectRecord;
                if (!status || rec.status === status) out.push(rec);
            }
        }
        return out.sort((a, b) => a.createdAt.localeCompare(b.createdAt));
    }

    updateProject(projectId: string, patch: Partial<Omit<ProjectRecord, "id" | "createdAt">>): ProjectRecord {
        const cur = this.getProject(projectId);
        if (!cur) throw new Error(`Unknown project: ${projectId}`);
        const updated: ProjectRecord = {
            ...cur,
            ...patch,
            id: cur.id,
            createdAt: cur.createdAt,
            linkedUnitIds: patch.linkedUnitIds ? [...new Set(patch.linkedUnitIds)] : cur.linkedUnitIds,
            updatedAt: new Date().toISOString(),
        };
        this.projectsMap().set(projectId, JSON.stringify(updated));
        return updated;
    }

    deleteProject(projectId: string): boolean {
        if (!this.getProject(projectId)) return false;
        this.projectsMap().delete(projectId);
        return true;
    }

    linkUnitToProject(projectId: string, unitId: string): ProjectRecord {
        const cur = this.getProject(projectId);
        if (!cur) throw new Error(`Unknown project: ${projectId}`);
        if (cur.linkedUnitIds.includes(unitId)) return cur;
        return this.updateProject(projectId, {linkedUnitIds: [...cur.linkedUnitIds, unitId]});
    }

    unlinkUnitFromProject(projectId: string, unitId: string): ProjectRecord {
        const cur = this.getProject(projectId);
        if (!cur) throw new Error(`Unknown project: ${projectId}`);
        return this.updateProject(projectId, {
            linkedUnitIds: cur.linkedUnitIds.filter(id => id !== unitId),
        });
    }

    openUnit(unitId: string): OfficeUnit {
        const cached = this.units.get(unitId);
        if (cached) return cached;

        const meta = this.getUnitMeta(unitId);
        if (!meta) throw new Error(`Unknown unit: ${unitId}`);

        const restored = this.restoredUnitStates.get(unitId);
        let unit: OfficeUnit;
        if (meta.kind === "sheet") {
            unit = new SheetUnit({
                id: unitId,
                actor: this.actor,
                restoredState: restored,
            });
        } else {
            const transport = this.hubProvider
                ? this.hubProvider.transportFor(
                    unitId,
                    this.actor,
                    treeSchemaForUnitKind(meta.kind),
                )
                : undefined;
            unit = new DocUnit({
                id: unitId,
                kind: meta.kind,
                actor: this.actor,
                transport,
                restoredState: restored,
            });
        }
        this.units.set(unitId, unit);
        return unit;
    }

    requireDocUnit(unitId: string): DocUnit {
        const unit = this.openUnit(unitId);
        if (!(unit instanceof DocUnit)) {
            throw new Error(`Unit ${unitId} is not a document/slide/board unit`);
        }
        return unit;
    }

    requireSheetUnit(unitId: string): SheetUnit {
        const unit = this.openUnit(unitId);
        if (!(unit instanceof SheetUnit)) {
            throw new Error(`Unit ${unitId} is not a sheet unit`);
        }
        return unit;
    }

    /**
     * Explicit local snapshot persistence (standalone / offline mode).
     */
    async saveLocal(): Promise<{savedUnits: string[]}> {
        if (this.mode !== "local") {
            throw new Error("saveLocal() is only available in local mode");
        }
        const metaState = this.metaClient.captureState();
        await this.storage.set(META_STORAGE_KEY, JSON.stringify(metaState));
        const savedUnits: string[] = [];
        for (const [id, unit] of this.units) {
            await this.storage.set(unitStorageKey(id), JSON.stringify(unit.captureState()));
            savedUnits.push(id);
        }
        return {savedUnits};
    }

    static async openLocal(
        storage: StorageAdapter,
        options: {actor?: string} = {},
    ): Promise<Workspace> {
        const rawMeta = await storage.get(META_STORAGE_KEY);
        if (!rawMeta) {
            throw new Error("No saved local workspace found in storage");
        }
        const metaState = JSON.parse(rawMeta) as {actor?: string};
        const ws = new Workspace({
            actor: options.actor ?? metaState.actor ?? "local-user",
            storage,
            restoredMetaState: metaState,
        });
        for (const meta of ws.listUnits()) {
            const rawUnit = await storage.get(unitStorageKey(meta.id));
            if (rawUnit) {
                ws.restoredUnitStates.set(meta.id, JSON.parse(rawUnit));
            }
        }
        return ws;
    }

    async openUnitReady(unitId: string, timeoutMs = 2000): Promise<OfficeUnit> {
        const unit = this.openUnit(unitId);
        if (unit instanceof DocUnit) {
            await unit.waitUntilReady(timeoutMs);
        }
        return unit;
    }

    dispose(options: {discardHistory?: boolean} = {}): void {
        for (const unit of this.units.values()) {
            if (unit instanceof DocUnit) unit.dispose(options);
            else unit.dispose();
        }
        this.units.clear();
        if (options.discardHistory && this.metaClient.mode === "sync") {
            this.metaClient.clearHistory();
        }
        this.metaClient.dispose();
    }
}
