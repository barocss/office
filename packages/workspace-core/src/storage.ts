export interface StorageAdapter {
    get(key: string): Promise<string | null>;
    set(key: string, value: string): Promise<void>;
    delete(key: string): Promise<void>;
    listKeys(prefix?: string): Promise<string[]>;
}

/**
 * In-memory storage adapter for tests, ephemeral sessions, and headless runs.
 */
export class MemoryStorageAdapter implements StorageAdapter {
    private readonly store = new Map<string, string>();

    async get(key: string): Promise<string | null> {
        return this.store.get(key) ?? null;
    }

    async set(key: string, value: string): Promise<void> {
        this.store.set(key, value);
    }

    async delete(key: string): Promise<void> {
        this.store.delete(key);
    }

    async listKeys(prefix = ""): Promise<string[]> {
        return [...this.store.keys()].filter(k => k.startsWith(prefix)).sort();
    }
}

/**
 * Minimal browser localStorage wrapper (safe to import in Node as long as instantiated in browser).
 */
export class BrowserLocalStorageAdapter implements StorageAdapter {
    private readonly namespace: string;

    constructor(namespace = "doc-office:") {
        this.namespace = namespace;
    }

    private storage(): Storage {
        if (typeof globalThis.localStorage === "undefined") {
            throw new Error("BrowserLocalStorageAdapter requires window.localStorage");
        }
        return globalThis.localStorage;
    }

    async get(key: string): Promise<string | null> {
        return this.storage().getItem(this.namespace + key);
    }

    async set(key: string, value: string): Promise<void> {
        this.storage().setItem(this.namespace + key, value);
    }

    async delete(key: string): Promise<void> {
        this.storage().removeItem(this.namespace + key);
    }

    async listKeys(prefix = ""): Promise<string[]> {
        const s = this.storage();
        const fullPrefix = this.namespace + prefix;
        const keys: string[] = [];
        for (let i = 0; i < s.length; i++) {
            const k = s.key(i);
            if (k && k.startsWith(fullPrefix)) keys.push(k.slice(this.namespace.length));
        }
        return keys.sort();
    }
}

export interface IndexedDbStorageOptions {
    dbName?: string;
    storeName?: string;
    namespace?: string;
    /** Optional IDBFactory override (useful for tests or custom environments). */
    indexedDB?: IDBFactory;
}

export interface StorageMigrationOptions {
    /** Optional key prefix filter when migrating from a legacy StorageAdapter. */
    prefix?: string;
    /** Overwrite existing keys in the destination IndexedDB store (default: false). */
    overwrite?: boolean;
    /** Delete successfully migrated keys from the source adapter (default: false). */
    deleteSource?: boolean;
}

export interface StorageMigrationResult {
    migratedKeys: string[];
    skippedKeys: string[];
}

function idbRequestToPromise<T>(request: IDBRequest<T>): Promise<T> {
    return new Promise<T>((resolve, reject) => {
        request.onsuccess = () => resolve(request.result);
        request.onerror = () => reject(request.error ?? new Error("IndexedDB request failed"));
    });
}

function idbTransactionComplete(tx: IDBTransaction): Promise<void> {
    return new Promise<void>((resolve, reject) => {
        tx.oncomplete = () => resolve();
        tx.onerror = () => reject(tx.error ?? new Error("IndexedDB transaction failed"));
        tx.onabort = () => reject(tx.error ?? new Error("IndexedDB transaction aborted"));
    });
}

/**
 * Browser IndexedDB StorageAdapter for Guest Cloud Office workspaces.
 * Overcomes the ~5MB localStorage ceiling while preserving full StorageAdapter compatibility.
 */
export class IndexedDbStorageAdapter implements StorageAdapter {
    readonly dbName: string;
    readonly storeName: string;
    readonly namespace: string;
    private readonly factory?: IDBFactory;
    private dbPromise: Promise<IDBDatabase> | null = null;

    constructor(options: IndexedDbStorageOptions = {}) {
        this.dbName = options.dbName ?? "barocss-office-guest";
        this.storeName = options.storeName ?? "kv";
        this.namespace = options.namespace ?? "doc-office:";
        this.factory = options.indexedDB;
    }

    private resolveFactory(): IDBFactory {
        const idb = this.factory ?? (typeof globalThis.indexedDB !== "undefined" ? globalThis.indexedDB : undefined);
        if (!idb) {
            throw new Error("IndexedDbStorageAdapter requires window.indexedDB (or an injected IDBFactory)");
        }
        return idb;
    }

    private openDb(): Promise<IDBDatabase> {
        if (this.dbPromise) return this.dbPromise;
        const idb = this.resolveFactory();
        this.dbPromise = new Promise<IDBDatabase>((resolve, reject) => {
            const req = idb.open(this.dbName, 1);
            req.onupgradeneeded = () => {
                const db = req.result;
                if (!db.objectStoreNames.contains(this.storeName)) {
                    db.createObjectStore(this.storeName);
                }
            };
            req.onsuccess = () => {
                const db = req.result;
                db.onversionchange = () => {
                    db.close();
                    this.dbPromise = null;
                };
                resolve(db);
            };
            req.onerror = () => {
                this.dbPromise = null;
                reject(req.error ?? new Error(`Failed to open IndexedDB database "${this.dbName}"`));
            };
        });
        return this.dbPromise;
    }

    async get(key: string): Promise<string | null> {
        const db = await this.openDb();
        const tx = db.transaction(this.storeName, "readonly");
        const store = tx.objectStore(this.storeName);
        const value = await idbRequestToPromise(store.get(this.namespace + key));
        return typeof value === "string" ? value : null;
    }

    async set(key: string, value: string): Promise<void> {
        const db = await this.openDb();
        const tx = db.transaction(this.storeName, "readwrite");
        const store = tx.objectStore(this.storeName);
        const done = idbTransactionComplete(tx);
        await idbRequestToPromise(store.put(value, this.namespace + key));
        await done;
    }

    async delete(key: string): Promise<void> {
        const db = await this.openDb();
        const tx = db.transaction(this.storeName, "readwrite");
        const store = tx.objectStore(this.storeName);
        const done = idbTransactionComplete(tx);
        await idbRequestToPromise(store.delete(this.namespace + key));
        await done;
    }

    async listKeys(prefix = ""): Promise<string[]> {
        const db = await this.openDb();
        const tx = db.transaction(this.storeName, "readonly");
        const store = tx.objectStore(this.storeName);
        const allKeys = await idbRequestToPromise(store.getAllKeys());
        const fullPrefix = this.namespace + prefix;
        const matched: string[] = [];
        for (const rawKey of allKeys) {
            if (typeof rawKey === "string" && rawKey.startsWith(fullPrefix)) {
                matched.push(rawKey.slice(this.namespace.length));
            }
        }
        return matched.sort();
    }

    async clear(prefix = ""): Promise<void> {
        const keys = await this.listKeys(prefix);
        if (keys.length === 0) return;
        const db = await this.openDb();
        const tx = db.transaction(this.storeName, "readwrite");
        const store = tx.objectStore(this.storeName);
        const done = idbTransactionComplete(tx);
        for (const key of keys) {
            store.delete(this.namespace + key);
        }
        await done;
    }

    /**
     * One-time idempotent migration helper from a legacy StorageAdapter (e.g. BrowserLocalStorageAdapter).
     * Skips keys that already exist in IndexedDB unless `overwrite: true` is passed.
     */
    async migrateFrom(
        source: StorageAdapter,
        options: StorageMigrationOptions = {},
    ): Promise<StorageMigrationResult> {
        const keys = await source.listKeys(options.prefix ?? "");
        const migratedKeys: string[] = [];
        const skippedKeys: string[] = [];

        for (const key of keys) {
            const existing = await this.get(key);
            if (existing !== null && !options.overwrite) {
                skippedKeys.push(key);
                continue;
            }
            const value = await source.get(key);
            if (value === null) {
                skippedKeys.push(key);
                continue;
            }
            await this.set(key, value);
            migratedKeys.push(key);
            if (options.deleteSource) {
                await source.delete(key);
            }
        }

        return {migratedKeys, skippedKeys};
    }

    async close(): Promise<void> {
        if (!this.dbPromise) return;
        const db = await this.dbPromise;
        db.close();
        this.dbPromise = null;
    }
}
