import {
    Client,
    Doc,
    StructuralSheet,
    getAnnotations,
    readDocumentSlice,
} from "@barocss/doc-sync";
import type {
    AnnotationRecord,
    DocumentSlice,
    EditOp,
    LocalClientState,
    NodeJSON,
    Op,
    RecordOptions,
    Schema,
    SliceQuery,
    SparseCell,
    SparseCellPatch,
    SparseRange,
    SparseRangeEntry,
    StructuralSheetOp,
    StructuralSheetState,
} from "@barocss/doc-sync";
import type {Presence, PresenceInput, Transport} from "@barocss/doc-sync/sync";
import {
    OFFICE_SHEET_SCHEMA,
    OFFICE_SHEET_SCHEMA_VERSION,
    schemaVersionForUnitKind,
    treeSchemaForUnitKind,
} from "@barocss/office-schemas";
import type {OfficeUnitKind} from "@barocss/office-schemas";

export interface UnitRevisionBase {
    unitId: string;
    kind: OfficeUnitKind;
    schemaVersion: string;
    generation: number;
    revision: number;
    mode: "local" | "sync";
}

export interface PreviewEditsResult {
    base: UnitRevisionBase;
    before: NodeJSON;
    after: NodeJSON;
    ops: Op[];
}

export interface DocUnitOptions {
    id: string;
    kind: Exclude<OfficeUnitKind, "sheet">;
    actor: string;
    transport?: Transport;
    restoredState?: unknown;
}

/**
 * Unified CRDT wrapper for tree-based units (doc, slide, board).
 * Single source of truth: @barocss/doc-sync Client.
 */
export class DocUnit {
    readonly id: string;
    readonly kind: Exclude<OfficeUnitKind, "sheet">;
    readonly schema: Schema;
    readonly schemaVersion: string;
    readonly client: Client;

    constructor(options: DocUnitOptions) {
        this.id = options.id;
        this.kind = options.kind;
        this.schema = treeSchemaForUnitKind(options.kind);
        this.schemaVersion = schemaVersionForUnitKind(options.kind);

        if (options.restoredState !== undefined) {
            if (options.transport) {
                throw new Error("Restored local state cannot be opened directly with a sync transport");
            }
            this.client = Client.fromState(options.restoredState, {schema: this.schema});
        } else {
            this.client = new Client({
                schema: this.schema,
                actor: options.actor,
                transport: options.transport,
            });
            if (options.transport) {
                this.client.connect();
            }
        }
    }

    get mode(): "local" | "sync" {
        return this.client.mode;
    }

    get actor(): string {
        return this.client.actor;
    }

    revisionBase(): UnitRevisionBase {
        const stamp = this.client.stamp();
        return {
            unitId: this.id,
            kind: this.kind,
            schemaVersion: this.schemaVersion,
            generation: stamp.generation,
            revision: stamp.revision,
            mode: this.mode,
        };
    }

    readModel(): NodeJSON {
        return this.client.model();
    }

    /**
     * Bounded canonical slice read for AI agents and virtualized views.
     */
    readSlice(query: SliceQuery = {}): DocumentSlice {
        const detached = Doc.fromSnapshot(this.actor, this.client.snapshot(), this.schema);
        return readDocumentSlice(detached, query);
    }

    /**
     * Read persistent CRDT annotations (comments, AI citations, proposal anchors).
     */
    annotations(): AnnotationRecord[] {
        const detached = Doc.fromSnapshot(this.actor, this.client.snapshot(), this.schema);
        return getAnnotations(detached);
    }

    /**
     * Pure read-only preview of model edits on a detached candidate doc.
     * Never mutates live document, History, or pending queue.
     */
    previewEdits(edits: EditOp[]): PreviewEditsResult {
        const base = this.revisionBase();
        const before = this.readModel();
        const candidate = Doc.fromSnapshot(this.actor, this.client.snapshot(), this.schema);
        const {ops} = candidate.edit(edits);
        const after = candidate.toJSON();
        return {base, before, after, ops};
    }

    edit(edits: EditOp[], record?: RecordOptions | null): Op[] {
        return this.client.edit(edits, record);
    }

    undo(): string | null {
        return this.client.undo();
    }

    redo(): string | null {
        return this.client.redo();
    }

    presence(): Presence[] {
        return [...this.client.presence()];
    }

    setPresence(value: PresenceInput): void {
        this.client.setPresence(value);
    }

    captureState(): LocalClientState {
        return this.client.captureState();
    }

    async waitUntilReady(timeoutMs = 2000): Promise<void> {
        if (this.mode === "local" || this.client.synchronized) return;
        await new Promise<void>((resolve, reject) => {
            const timer = setTimeout(() => {
                stop();
                reject(new Error(`Timed out waiting for unit ${this.id} to synchronize`));
            }, timeoutMs);
            const stop = this.client.subscribe({
                update: () => {
                    if (this.client.synchronized) {
                        clearTimeout(timer);
                        stop();
                        resolve();
                    }
                },
            });
            if (this.client.synchronized) {
                clearTimeout(timer);
                stop();
                resolve();
            }
        });
    }

    dispose(options: {discardHistory?: boolean} = {}): void {
        if (options.discardHistory && this.mode === "sync") {
            this.client.clearHistory();
        }
        this.client.dispose();
    }
}

export interface SheetUnitOptions {
    id: string;
    actor: string;
    rows?: number;
    columns?: number;
    restoredState?: unknown;
}

export interface SheetCellPreview {
    row: number;
    column: number;
    before: SparseCell;
    after: SparseCell;
    patch: SparseCellPatch;
}

/**
 * Unified CRDT wrapper for StructuralSheet units.
 * Designed for Canvas 2D virtualized grids with stable row/column identities.
 */
export class SheetUnit {
    readonly id: string;
    readonly kind = "sheet" as const;
    readonly schemaVersion = OFFICE_SHEET_SCHEMA_VERSION;
    readonly sheet: StructuralSheet;
    readonly actor: string;
    private revisionCounter = 0;
    private readonly localOpListeners = new Set<(ops: StructuralSheetOp[]) => void>();

    constructor(options: SheetUnitOptions) {
        this.id = options.id;
        this.actor = options.actor;
        if (options.restoredState !== undefined) {
            this.sheet = StructuralSheet.fromState(options.restoredState);
        } else {
            this.sheet = new StructuralSheet({
                actor: options.actor,
                sheetId: options.id,
                rows: options.rows ?? 1000,
                columns: options.columns ?? 52,
                schema: OFFICE_SHEET_SCHEMA,
            });
        }
    }

    get mode(): "local" {
        return "local";
    }

    revisionBase(): UnitRevisionBase {
        return {
            unitId: this.id,
            kind: "sheet",
            schemaVersion: this.schemaVersion,
            generation: 1,
            revision: this.revisionCounter,
            mode: "local",
        };
    }

    get rows(): number {
        return this.sheet.rows;
    }

    get columns(): number {
        return this.sheet.columns;
    }

    getCell(row: number, column: number): SparseCell {
        return this.sheet.getCell(row, column);
    }

    readRange(range: SparseRange): SparseRangeEntry[] {
        return this.sheet.getRange(range);
    }

    subscribeLocalOps(listener: (ops: StructuralSheetOp[]) => void): () => void {
        this.localOpListeners.add(listener);
        return () => this.localOpListeners.delete(listener);
    }

    private notifyLocalOps(ops: StructuralSheetOp[]): void {
        if (!ops.length) return;
        this.revisionCounter += 1;
        for (const listener of this.localOpListeners) listener(ops);
    }

    setCell(row: number, column: number, patch: SparseCellPatch): StructuralSheetOp[] {
        const ops = this.sheet.setCell(row, column, patch);
        this.notifyLocalOps(ops);
        return ops;
    }

    insertRows(index: number, count = 1): StructuralSheetOp[] {
        const ops = this.sheet.insertRows(index, count);
        this.notifyLocalOps(ops);
        return ops;
    }

    deleteRows(index: number, count = 1): StructuralSheetOp[] {
        const ops = this.sheet.deleteRows(index, count);
        this.notifyLocalOps(ops);
        return ops;
    }

    insertColumns(index: number, count = 1): StructuralSheetOp[] {
        const ops = this.sheet.insertColumns(index, count);
        this.notifyLocalOps(ops);
        return ops;
    }

    deleteColumns(index: number, count = 1): StructuralSheetOp[] {
        const ops = this.sheet.deleteColumns(index, count);
        this.notifyLocalOps(ops);
        return ops;
    }

    moveRows(index: number, count: number, destination: number): StructuralSheetOp[] {
        const ops = this.sheet.moveRows(index, count, destination);
        this.notifyLocalOps(ops);
        return ops;
    }

    receive(ops: readonly StructuralSheetOp[]): void {
        this.sheet.receive(ops);
        if (ops.length) this.revisionCounter += 1;
    }

    previewCellPatches(patches: Array<{row: number; column: number; patch: SparseCellPatch}>): {
        base: UnitRevisionBase;
        changes: SheetCellPreview[];
    } {
        const base = this.revisionBase();
        const detached = StructuralSheet.fromState(this.sheet.captureState());
        const changes: SheetCellPreview[] = [];
        for (const item of patches) {
            const before = detached.getCell(item.row, item.column);
            detached.setCell(item.row, item.column, item.patch);
            const after = detached.getCell(item.row, item.column);
            changes.push({row: item.row, column: item.column, before, after, patch: item.patch});
        }
        return {base, changes};
    }

    undo(): StructuralSheetOp[] {
        const ops = this.sheet.undo();
        this.notifyLocalOps(ops);
        return ops;
    }

    redo(): StructuralSheetOp[] {
        const ops = this.sheet.redo();
        this.notifyLocalOps(ops);
        return ops;
    }

    captureState(): StructuralSheetState {
        return this.sheet.captureState();
    }

    dispose(): void {
        // No external handles in local StructuralSheet yet.
    }
}

export type OfficeUnit = DocUnit | SheetUnit;
