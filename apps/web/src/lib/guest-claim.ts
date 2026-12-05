import {BrowserLocalStorageAdapter, IndexedDbStorageAdapter} from "@barocss/office-core";
import type {StorageAdapter, Workspace} from "@barocss/office-core";
import {exportWorkspaceSnapshot} from "@barocss/office-sdk";
import type {SerializedWorkspaceSnapshot} from "@barocss/office-schemas";

const migratedPrefixes = new Set<string>();

/**
 * Creates a browser storage adapter for guest/local workspaces.
 * Uses IndexedDB when available (avoiding the ~5MB localStorage ceiling) and
 * lazily migrates legacy `BrowserLocalStorageAdapter` records on first use.
 */
export function createGuestStorageAdapter(workspaceId: string): StorageAdapter {
    const namespace = `doc-office-v3:${workspaceId}:`;
    if (typeof indexedDB !== "undefined") {
        const idb = new IndexedDbStorageAdapter({namespace});
        if (!migratedPrefixes.has(namespace) && typeof window !== "undefined") {
            migratedPrefixes.add(namespace);
            try {
                const legacy = new BrowserLocalStorageAdapter(namespace);
                void idb.migrateFrom(legacy, {deleteSource: false}).catch(() => {
                    // Non-fatal: keep IndexedDB functional even if migration fails
                });
            } catch {
                // Ignore legacy storage errors
            }
        }
        return idb;
    }
    return new BrowserLocalStorageAdapter(namespace);
}

export interface PendingGuestClaim {
    idempotencyKey: string;
    sourceWorkspaceId: string;
    unitCount: number;
    snapshot: SerializedWorkspaceSnapshot;
}

/**
 * Extracts a portable snapshot from a guest Workspace when it contains
 * user-facing units that can be claimed into an authenticated cloud workspace.
 */
export function extractClaimableGuestSnapshot(
    workspace: Workspace,
    sourceWorkspaceId: string,
): PendingGuestClaim | null {
    const units = workspace.listUnits();
    if (units.length === 0) return null;
    try {
        const snapshot = exportWorkspaceSnapshot(workspace);
        if (!snapshot.units || snapshot.units.length === 0) return null;
        return {
            idempotencyKey: `guest-claim:${sourceWorkspaceId}:${Date.now().toString(36)}`,
            sourceWorkspaceId,
            unitCount: snapshot.units.length,
            snapshot,
        };
    } catch {
        return null;
    }
}

export interface ClaimGuestSnapshotResult {
    ok: boolean;
    importedCount: number;
    deduplicated: boolean;
    importedUnits: Array<{
        oldId: string;
        newId: string;
        kind: string;
        title: string;
        status: "imported" | "renamed" | "overwritten" | "skipped";
    }>;
    error?: string;
}

/**
 * Uploads a guest snapshot to `POST /api/w/:wsId/import-snapshot` with idempotency
 * and non-destructive `rename` conflict handling.
 */
export async function claimGuestSnapshotToWorkspace(
    workspaceId: string,
    claim: PendingGuestClaim,
    conflictStrategy: "rename" | "overwrite" | "skip" = "rename",
): Promise<ClaimGuestSnapshotResult> {
    const res = await fetch(`/api/w/${encodeURIComponent(workspaceId)}/import-snapshot`, {
        method: "POST",
        credentials: "include",
        headers: {"content-type": "application/json"},
        body: JSON.stringify({
            idempotencyKey: claim.idempotencyKey,
            conflictStrategy,
            snapshot: claim.snapshot,
        }),
    });
    const data = (await res.json().catch(() => ({}))) as Partial<ClaimGuestSnapshotResult> & {
        error?: string;
    };
    if (!res.ok) {
        return {
            ok: false,
            importedCount: 0,
            deduplicated: false,
            importedUnits: [],
            error: data.error || `HTTP ${res.status}`,
        };
    }
    return {
        ok: true,
        importedCount: typeof data.importedCount === "number" ? data.importedCount : 0,
        deduplicated: Boolean(data.deduplicated),
        importedUnits: Array.isArray(data.importedUnits) ? data.importedUnits : [],
    };
}
