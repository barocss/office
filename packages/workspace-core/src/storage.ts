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
