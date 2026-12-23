import type {SparseCellPatch} from "@barocss/doc-sync";
import {DocUnit, SheetUnit, Workspace} from "@barocss/office-core";
import {WORKSPACE_SNAPSHOT_SCHEMA_VERSION, migrateWorkspaceSnapshot} from "@barocss/office-schemas";
import type {OfficeUnitKind, SerializedWorkspaceSnapshot} from "@barocss/office-schemas";
import {getWorkspaceNamedRangesMap} from "./binding.js";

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
 * Exports all units, projects, and namedRanges in a Workspace into
 * a portable v2 JSON snapshot 100% compatible with CLI/MCP `--file ./workspace.json`.
 */
export function exportWorkspaceSnapshot(workspace: Workspace): SerializedWorkspaceSnapshot & {version: number} {
    const projects = workspace.listProjects();
    const namedRangesMap = getWorkspaceNamedRangesMap(workspace);
    const namedRanges = Object.keys(namedRangesMap).length > 0 ? {...namedRangesMap} : undefined;

    const out: SerializedWorkspaceSnapshot & {version: number} = {
        version: WORKSPACE_SNAPSHOT_SCHEMA_VERSION,
        units: [],
        ...(projects.length > 0 ? {projects: structuredClone(projects)} : {}),
        ...(namedRanges ? {namedRanges} : {}),
    };
    for (const meta of workspace.listUnits()) {
        const u = workspace.openUnit(meta.id);
        const commonMeta = {
            ...(meta.folderId !== undefined ? {folderId: meta.folderId} : {}),
            ...(meta.teamspaceId !== undefined ? {teamspaceId: meta.teamspaceId} : {}),
            ...(meta.classification !== undefined ? {classification: meta.classification} : {}),
        };
        if (u instanceof SheetUnit) {
            const rowCount = Math.max(1, u.rows);
            const columnCount = Math.max(1, u.columns);
            const entries = u.readRange({
                row: 0,
                column: 0,
                rowCount,
                columnCount,
                limit: 100_000,
            });
            out.units.push({
                id: meta.id,
                kind: "sheet",
                title: meta.title,
                schemaVersion: meta.schemaVersion,
                rows: rowCount,
                columns: columnCount,
                ...commonMeta,
                cells: entries.map(e => ({row: e.row, col: e.column, cell: {...e.cell}})),
            });
        } else if (u instanceof DocUnit) {
            out.units.push({
                id: meta.id,
                kind: meta.kind,
                title: meta.title,
                schemaVersion: meta.schemaVersion,
                ...commonMeta,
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
        const incomingProjectIds = new Set((snapshot.projects ?? []).map(p => p.id));
        for (const existingProj of workspace.listProjects()) {
            if (!incomingProjectIds.has(existingProj.id)) {
                workspace.deleteProject(existingProj.id);
            }
        }
        const existingRanges = getWorkspaceNamedRangesMap(workspace);
        for (const k of Object.keys(existingRanges)) {
            delete existingRanges[k];
        }
    }

    if (Array.isArray(snapshot.projects)) {
        for (const proj of snapshot.projects) {
            if (!proj || typeof proj.id !== "string" || !proj.id) continue;
            if (!workspace.getProject(proj.id)) {
                workspace.createProject({
                    id: proj.id,
                    key: proj.key,
                    name: proj.name,
                    description: proj.description,
                    status: proj.status,
                    owner: proj.owner,
                    targetRelease: proj.targetRelease,
                    color: proj.color,
                    primarySpecId: proj.primarySpecId,
                    defaultDbUnitId: proj.defaultDbUnitId,
                    defaultSheetUnitId: proj.defaultSheetUnitId,
                    defaultSlideUnitId: proj.defaultSlideUnitId,
                    defaultBoardUnitId: proj.defaultBoardUnitId,
                    constitution: proj.constitution,
                    nonGoals: proj.nonGoals,
                    linkedUnitIds: proj.linkedUnitIds,
                });
            } else {
                const {id: _id, createdAt: _createdAt, ...patch} = proj;
                workspace.updateProject(proj.id, patch);
            }
        }
    }

    if (snapshot.namedRanges && typeof snapshot.namedRanges === "object") {
        const map = getWorkspaceNamedRangesMap(workspace);
        for (const [k, v] of Object.entries(snapshot.namedRanges)) {
            if (typeof k === "string" && typeof v === "string" && k.trim() && v.trim()) {
                map[k.trim().toUpperCase()] = v.trim();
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
                : (workspace.createUnit({
                      id: u.id,
                      kind: "sheet",
                      title: u.title,
                      ...(u.folderId !== undefined ? {folderId: u.folderId} : {}),
                      ...(u.teamspaceId !== undefined ? {teamspaceId: u.teamspaceId} : {}),
                      ...(u.classification !== undefined ? {classification: u.classification} : {}),
                  }) as SheetUnit);
            if (workspace.getUnitMeta(u.id)?.title !== u.title) {
                workspace.renameUnit(u.id, u.title);
            }
            if (u.folderId !== undefined) workspace.setUnitFolder(u.id, u.folderId);
            if (u.teamspaceId !== undefined) workspace.setUnitTeamspace(u.id, u.teamspaceId);
            if (u.classification !== undefined) workspace.setUnitClassification(u.id, u.classification);

            // Clear existing populated cells (including merged-cell state) bounded safely to sheet dimensions
            const prevEntries = sheet.readRange({
                row: 0,
                column: 0,
                rowCount: Math.max(1, sheet.rows),
                columnCount: Math.max(1, sheet.columns),
                limit: 100_000,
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
                    mergeRows: 1,
                    mergeCols: 1,
                    mergedBy: "",
                    updatedBy: "",
                    provenance: "",
                });
            }
            for (const c of u.cells ?? []) {
                if (c.row < 0 || c.col < 0 || c.row >= sheet.rows || c.col >= sheet.columns) continue;
                sheet.setCell(c.row, c.col, {...(c.cell as SparseCellPatch)});
            }
            unitIds.push(u.id);
        } else {
            const kind = u.kind as Exclude<OfficeUnitKind, "sheet">;
            const doc = workspace.getUnitMeta(u.id)
                ? (workspace.openUnit(u.id) as DocUnit)
                : (workspace.createUnit({
                      id: u.id,
                      kind,
                      title: u.title,
                      ...(u.folderId !== undefined ? {folderId: u.folderId} : {}),
                      ...(u.teamspaceId !== undefined ? {teamspaceId: u.teamspaceId} : {}),
                      ...(u.classification !== undefined ? {classification: u.classification} : {}),
                  }) as DocUnit);
            if (workspace.getUnitMeta(u.id)?.title !== u.title) {
                workspace.renameUnit(u.id, u.title);
            }
            if (u.folderId !== undefined) workspace.setUnitFolder(u.id, u.folderId);
            if (u.teamspaceId !== undefined) workspace.setUnitTeamspace(u.id, u.teamspaceId);
            if (u.classification !== undefined) workspace.setUnitClassification(u.id, u.classification);

            if (Array.isArray(u.children)) {
                const curLen = doc.readModel().children?.length ?? 0;
                if (u.children.length > 0) {
                    doc.edit([
                        {op: "insert", at: [0], content: structuredClone(u.children)},
                        ...(curLen > 0 ? [{op: "delete" as const, at: [u.children.length], count: curLen}] : []),
                    ]);
                } else if (curLen > 0) {
                    doc.edit([{op: "delete", at: [0], count: curLen}]);
                }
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
