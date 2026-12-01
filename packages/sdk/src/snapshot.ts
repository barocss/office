import type {SparseCellPatch} from "@barocss/doc-sync";
import {DocUnit, SheetUnit, Workspace} from "@barocss/office-core";
import {WORKSPACE_SNAPSHOT_SCHEMA_VERSION, migrateWorkspaceSnapshot} from "@barocss/office-schemas";
import type {OfficeUnitKind, SerializedWorkspaceSnapshot} from "@barocss/office-schemas";

export interface WorkspaceCheckpoint {
    id: string;
    label: string;
    createdAt: string;
    unitCount: number;
    snapshot: SerializedWorkspaceSnapshot & {version: number};
}

export interface ImportWorkspaceSnapshotResult {
    migrated: boolean;
    steps: string[];
    importedUnits: number;
    unitIds: string[];
}

/**
 * Exports all units (Docs, Sheets, Slides, Boards, Forms) in a Workspace into
 * a portable v2 JSON snapshot 100% compatible with CLI/MCP `--file ./workspace.json`.
 */
export function exportWorkspaceSnapshot(workspace: Workspace): SerializedWorkspaceSnapshot & {version: number} {
    const out: SerializedWorkspaceSnapshot & {version: number} = {
        version: WORKSPACE_SNAPSHOT_SCHEMA_VERSION,
        units: [],
    };
    for (const meta of workspace.listUnits()) {
        const u = workspace.openUnit(meta.id);
        if (u instanceof SheetUnit) {
            const entries = u.readRange({
                row: 0,
                column: 0,
                rowCount: Math.max(200, u.rows),
                columnCount: Math.max(52, u.columns),
                limit: 50_000,
            });
            out.units.push({
                id: meta.id,
                kind: "sheet",
                title: meta.title,
                schemaVersion: meta.schemaVersion,
                cells: entries.map(e => ({row: e.row, col: e.column, cell: {...e.cell}})),
            });
        } else if (u instanceof DocUnit) {
            out.units.push({
                id: meta.id,
                kind: meta.kind,
                title: meta.title,
                schemaVersion: meta.schemaVersion,
                children: structuredClone(u.readModel().children ?? []),
            });
        }
    }
    return out;
}

/**
 * Imports a portable JSON workspace snapshot (v1 or v2) into an existing Workspace.
 * Automatically runs `migrateWorkspaceSnapshot()` so older files upgrade cleanly.
 */
export function importWorkspaceSnapshot(
    workspace: Workspace,
    raw: SerializedWorkspaceSnapshot,
    options: {replace?: boolean} = {},
): ImportWorkspaceSnapshotResult {
    const migration = migrateWorkspaceSnapshot(raw);
    const snapshot = migration.snapshot;
    const incomingIds = new Set(snapshot.units.map(u => u.id));

    if (options.replace) {
        for (const existing of workspace.listUnits()) {
            if (!incomingIds.has(existing.id)) {
                workspace.deleteUnit(existing.id);
            }
        }
    }

    const unitIds: string[] = [];
    for (const u of snapshot.units) {
        const existingMeta = workspace.getUnitMeta(u.id);
        if (existingMeta && existingMeta.kind !== u.kind) {
            workspace.deleteUnit(u.id);
        }

        if (u.kind === "sheet") {
            const sheet = workspace.getUnitMeta(u.id)
                ? (workspace.openUnit(u.id) as SheetUnit)
                : (workspace.createUnit({id: u.id, kind: "sheet", title: u.title}) as SheetUnit);
            if (workspace.getUnitMeta(u.id)?.title !== u.title) {
                workspace.renameUnit(u.id, u.title);
            }
            // Clear existing populated cells before restoring snapshot cells
            const prevEntries = sheet.readRange({
                row: 0,
                column: 0,
                rowCount: Math.max(200, sheet.rows),
                columnCount: Math.max(52, sheet.columns),
                limit: 50_000,
            });
            for (const prev of prevEntries) {
                sheet.setCell(prev.row, prev.column, {
                    value: null,
                    formula: "",
                    fill: "",
                    textColor: "",
                    bold: false,
                    italic: false,
                    underline: false,
                    strike: false,
                    align: "",
                    valign: "",
                    numberFormat: "",
                    border: "",
                    wrapText: false,
                    hyperlink: "",
                    note: "",
                    condFormat: "",
                    validation: "",
                    updatedBy: "",
                    provenance: "",
                });
            }
            for (const c of u.cells ?? []) {
                sheet.setCell(c.row, c.col, {...(c.cell as SparseCellPatch)});
            }
            unitIds.push(u.id);
        } else {
            const kind = u.kind as Exclude<OfficeUnitKind, "sheet">;
            const doc = workspace.getUnitMeta(u.id)
                ? (workspace.openUnit(u.id) as DocUnit)
                : (workspace.createUnit({id: u.id, kind, title: u.title}) as DocUnit);
            if (workspace.getUnitMeta(u.id)?.title !== u.title) {
                workspace.renameUnit(u.id, u.title);
            }
            if (Array.isArray(u.children) && u.children.length > 0) {
                const curLen = doc.readModel().children?.length ?? 0;
                doc.edit([
                    {op: "insert", at: [0], content: structuredClone(u.children)},
                    ...(curLen > 0 ? [{op: "delete" as const, at: [u.children.length], count: curLen}] : []),
                ]);
            }
            unitIds.push(u.id);
        }
    }

    return {
        migrated: migration.migrated,
        steps: migration.steps,
        importedUnits: unitIds.length,
        unitIds,
    };
}
