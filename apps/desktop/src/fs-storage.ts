import {BrowserLocalStorageAdapter, IndexedDbStorageAdapter} from "@barocss/office-core";
import type {StorageAdapter} from "@barocss/office-core";

export type TauriInvokeFn = <T = unknown>(command: string, args?: Record<string, unknown>) => Promise<T>;

export interface TauriFsStorageOptions {
    /** Key namespace prefix (e.g. "doc-office-v3:ws-personal:"). */
    namespace?: string;
    /** Optional Tauri `invoke` override (useful for tests or custom IPC bridges). */
    invoke?: TauriInvokeFn;
}

interface TauriGlobalLike {
    __TAURI__?: {
        core?: {invoke?: TauriInvokeFn};
        invoke?: TauriInvokeFn;
    };
    __TAURI_INTERNALS__?: {
        invoke?: TauriInvokeFn;
    };
}

/**
 * Returns true when running inside a Tauri 2.0 desktop WebView runtime.
 */
export function isTauriDesktopRuntime(): boolean {
    const g = globalThis as unknown as TauriGlobalLike;
    return Boolean(g.__TAURI__?.core?.invoke || g.__TAURI__?.invoke || g.__TAURI_INTERNALS__?.invoke);
}

function resolveTauriInvoke(override?: TauriInvokeFn): TauriInvokeFn {
    if (override) return override;
    const g = globalThis as unknown as TauriGlobalLike;
    const fn = g.__TAURI__?.core?.invoke ?? g.__TAURI__?.invoke ?? g.__TAURI_INTERNALS__?.invoke;
    if (!fn) {
        throw new Error("TauriFsStorageAdapter requires a Tauri 2.0 desktop runtime (or an injected invoke function)");
    }
    return fn;
}

/**
 * Local filesystem StorageAdapter backed by Tauri 2.0 Rust IPC commands
 * (`office_kv_get`, `office_kv_set`, `office_kv_delete`, `office_kv_list_keys`).
 */
export class TauriFsStorageAdapter implements StorageAdapter {
    readonly namespace: string;
    private readonly invokeFn?: TauriInvokeFn;

    constructor(options: TauriFsStorageOptions = {}) {
        this.namespace = options.namespace ?? "doc-office:";
        this.invokeFn = options.invoke;
    }

    private invoke<T>(command: string, args: Record<string, unknown>): Promise<T> {
        return resolveTauriInvoke(this.invokeFn)<T>(command, args);
    }

    async get(key: string): Promise<string | null> {
        const value = await this.invoke<string | null>("office_kv_get", {
            key: this.namespace + key,
        });
        return typeof value === "string" ? value : null;
    }

    async set(key: string, value: string): Promise<void> {
        await this.invoke<void>("office_kv_set", {
            key: this.namespace + key,
            value,
        });
    }

    async delete(key: string): Promise<void> {
        await this.invoke<void>("office_kv_delete", {
            key: this.namespace + key,
        });
    }

    async listKeys(prefix = ""): Promise<string[]> {
        const fullPrefix = this.namespace + prefix;
        const rawKeys = await this.invoke<string[]>("office_kv_list_keys", {
            prefix: fullPrefix,
        });
        return rawKeys
            .filter(k => typeof k === "string" && k.startsWith(fullPrefix))
            .map(k => k.slice(this.namespace.length))
            .sort();
    }
}

/**
 * Picks the best available local storage adapter for Desktop -> Web environments:
 * 1. Tauri 2.0 native filesystem (`TauriFsStorageAdapter`)
 * 2. Browser IndexedDB (`IndexedDbStorageAdapter`)
 * 3. Browser localStorage (`BrowserLocalStorageAdapter`)
 */
export function createDesktopStorageAdapter(workspaceId: string, invokeOverride?: TauriInvokeFn): StorageAdapter {
    const namespace = `doc-office-v3:${workspaceId}:`;
    if (invokeOverride || isTauriDesktopRuntime()) {
        return new TauriFsStorageAdapter({namespace, invoke: invokeOverride});
    }
    if (typeof indexedDB !== "undefined") {
        return new IndexedDbStorageAdapter({namespace});
    }
    return new BrowserLocalStorageAdapter(namespace);
}

export interface OfflineSyncMutation {
    id: string;
    workspaceId: string;
    unitId: string;
    endpoint: string;
    payload: unknown;
    createdAt: string;
    attempts: number;
}

export interface OfflineSyncFlushResult {
    flushed: number;
    remaining: number;
    failedIds: string[];
}

/**
 * Durable offline mutation queue stored on any `StorageAdapter` (e.g. `TauriFsStorageAdapter`).
 * Buffers edits while offline and replays them in FIFO order once connectivity returns.
 */
export class OfflineSyncQueue {
    private readonly storage: StorageAdapter;
    private readonly storageKey: string;

    constructor(storage: StorageAdapter, storageKey = "__offline_sync_queue__") {
        this.storage = storage;
        this.storageKey = storageKey;
    }

    async list(): Promise<OfflineSyncMutation[]> {
        const raw = await this.storage.get(this.storageKey);
        if (!raw) return [];
        try {
            const parsed = JSON.parse(raw);
            return Array.isArray(parsed) ? (parsed as OfflineSyncMutation[]) : [];
        } catch {
            return [];
        }
    }

    private async save(items: OfflineSyncMutation[]): Promise<void> {
        if (items.length === 0) {
            await this.storage.delete(this.storageKey);
        } else {
            await this.storage.set(this.storageKey, JSON.stringify(items));
        }
    }

    async enqueue(
        mutation: Omit<OfflineSyncMutation, "id" | "createdAt" | "attempts"> & {id?: string},
    ): Promise<OfflineSyncMutation> {
        const items = await this.list();
        const entry: OfflineSyncMutation = {
            id: mutation.id ?? `mut_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 7)}`,
            workspaceId: mutation.workspaceId,
            unitId: mutation.unitId,
            endpoint: mutation.endpoint,
            payload: mutation.payload,
            createdAt: new Date().toISOString(),
            attempts: 0,
        };
        items.push(entry);
        await this.save(items);
        return entry;
    }

    async flush(
        sender: (mutation: OfflineSyncMutation) => Promise<boolean>,
    ): Promise<OfflineSyncFlushResult> {
        const items = await this.list();
        if (items.length === 0) {
            return {flushed: 0, remaining: 0, failedIds: []};
        }
        const remaining: OfflineSyncMutation[] = [];
        const failedIds: string[] = [];
        let flushed = 0;

        for (let i = 0; i < items.length; i++) {
            const item = items[i];
            try {
                const ok = await sender(item);
                if (ok) {
                    flushed += 1;
                } else {
                    failedIds.push(item.id);
                    remaining.push({...item, attempts: item.attempts + 1});
                    // Preserve strict FIFO ordering for subsequent mutations on failure
                    for (let j = i + 1; j < items.length; j++) {
                        remaining.push(items[j]);
                    }
                    break;
                }
            } catch {
                failedIds.push(item.id);
                remaining.push({...item, attempts: item.attempts + 1});
                for (let j = i + 1; j < items.length; j++) {
                    remaining.push(items[j]);
                }
                break;
            }
        }

        await this.save(remaining);
        return {flushed, remaining: remaining.length, failedIds};
    }

    async clear(): Promise<void> {
        await this.storage.delete(this.storageKey);
    }
}
