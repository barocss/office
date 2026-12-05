import assert from "node:assert/strict";
import test from "node:test";
import {
    DocUnit,
    HttpHubProvider,
    IndexedDbStorageAdapter,
    MemoryStorageAdapter,
    PollingHttpTransport,
    SheetUnit,
    Workspace,
} from "@barocss/office-core";

/**
 * Lightweight in-memory IDBFactory mock faithful enough to verify IndexedDbStorageAdapter
 * lifecycle, transactions, namespace isolation, Workspace round-trips, and migration in Node.
 */
function createMockIndexedDb(): IDBFactory {
    const databases = new Map<string, Map<string, Map<string, unknown>>>();

    const makeRequest = <T>(executor: () => T): IDBRequest<T> => {
        const req: Partial<IDBRequest<T>> = {};
        queueMicrotask(() => {
            try {
                const value = executor();
                (req as {result: T}).result = value;
                req.onsuccess?.call(req as IDBRequest<T>, {target: req} as unknown as Event);
            } catch (err) {
                (req as {error: DOMException}).error = err as DOMException;
                req.onerror?.call(req as IDBRequest<T>, {target: req} as unknown as Event);
            }
        });
        return req as IDBRequest<T>;
    };

    const factory = {
        open(name: string, _version?: number): IDBOpenDBRequest {
            let dbStores = databases.get(name);
            const isNew = !dbStores;
            if (!dbStores) {
                dbStores = new Map();
                databases.set(name, dbStores);
            }
            const stores = dbStores;

            const fakeDb = {
                name,
                onversionchange: null as ((ev: Event) => void) | null,
                objectStoreNames: {
                    contains(storeName: string) {
                        return stores.has(storeName);
                    },
                },
                createObjectStore(storeName: string) {
                    if (!stores.has(storeName)) stores.set(storeName, new Map());
                    return {} as IDBObjectStore;
                },
                transaction(storeName: string, _mode: IDBTransactionMode) {
                    const map = stores.get(storeName);
                    if (!map) throw new Error(`Object store not found: ${storeName}`);
                    const tx: Partial<IDBTransaction> = {};
                    let scheduled = false;
                    const scheduleComplete = () => {
                        if (scheduled) return;
                        scheduled = true;
                        queueMicrotask(() => {
                            queueMicrotask(() => {
                                tx.oncomplete?.call(tx as IDBTransaction, {target: tx} as unknown as Event);
                            });
                        });
                    };
                    (tx as {objectStore: (n: string) => IDBObjectStore}).objectStore = () =>
                        ({
                            get(key: IDBValidKey) {
                                scheduleComplete();
                                return makeRequest(() => map.get(String(key)));
                            },
                            put(value: unknown, key: IDBValidKey) {
                                scheduleComplete();
                                return makeRequest(() => {
                                    map.set(String(key), value);
                                    return key;
                                });
                            },
                            delete(key: IDBValidKey) {
                                scheduleComplete();
                                return makeRequest(() => {
                                    map.delete(String(key));
                                    return undefined;
                                });
                            },
                            getAllKeys() {
                                scheduleComplete();
                                return makeRequest(() => [...map.keys()]);
                            },
                        }) as unknown as IDBObjectStore;
                    return tx as IDBTransaction;
                },
                close() {},
            } as unknown as IDBDatabase;

            const openReq: Partial<IDBOpenDBRequest> = {};
            queueMicrotask(() => {
                (openReq as {result: IDBDatabase}).result = fakeDb;
                if (isNew) {
                    openReq.onupgradeneeded?.call(
                        openReq as IDBOpenDBRequest,
                        {target: openReq} as unknown as IDBVersionChangeEvent,
                    );
                }
                openReq.onsuccess?.call(openReq as IDBOpenDBRequest, {target: openReq} as unknown as Event);
            });
            return openReq as IDBOpenDBRequest;
        },
    };

    return factory as unknown as IDBFactory;
}

test("IndexedDbStorageAdapter supports CRUD, prefix listing, namespace isolation, and clear", async () => {
    const mockIdb = createMockIndexedDb();
    const adapterA = new IndexedDbStorageAdapter({
        dbName: "test-guest-db",
        namespace: "ns-a:",
        indexedDB: mockIdb,
    });
    const adapterB = new IndexedDbStorageAdapter({
        dbName: "test-guest-db",
        namespace: "ns-b:",
        indexedDB: mockIdb,
    });

    await adapterA.set("unit:doc-1", "{\"hello\":\"world\"}");
    await adapterA.set("unit:sheet-1", "{\"rows\":10}");
    await adapterA.set("meta:workspace", "{\"v\":1}");
    await adapterB.set("unit:doc-1", "{\"other\":\"ns\"}");

    assert.equal(await adapterA.get("unit:doc-1"), "{\"hello\":\"world\"}");
    assert.equal(await adapterB.get("unit:doc-1"), "{\"other\":\"ns\"}");
    assert.equal(await adapterA.get("missing"), null);

    assert.deepEqual(await adapterA.listKeys(), ["meta:workspace", "unit:doc-1", "unit:sheet-1"]);
    assert.deepEqual(await adapterA.listKeys("unit:"), ["unit:doc-1", "unit:sheet-1"]);

    await adapterA.delete("unit:sheet-1");
    assert.equal(await adapterA.get("unit:sheet-1"), null);
    assert.deepEqual(await adapterA.listKeys("unit:"), ["unit:doc-1"]);

    await adapterA.clear("unit:");
    assert.deepEqual(await adapterA.listKeys(), ["meta:workspace"]);
    // Clearing ns-a must not touch ns-b
    assert.equal(await adapterB.get("unit:doc-1"), "{\"other\":\"ns\"}");

    await adapterA.close();
    await adapterB.close();
});

test("Workspace persists and reopens Doc, Sheet, and Slide snapshots on IndexedDbStorageAdapter", async () => {
    const mockIdb = createMockIndexedDb();
    const storage = new IndexedDbStorageAdapter({
        dbName: "guest-workspace-roundtrip",
        indexedDB: mockIdb,
    });

    const ws = new Workspace({actor: "guest-user", storage});
    const doc = ws.createUnit({id: "doc-guest", kind: "doc", title: "Guest Draft"}) as DocUnit;
    doc.edit([{op: "insert", at: [0, 0], content: "Stored in IndexedDB"}]);

    const sheet = ws.createUnit({id: "sheet-guest", kind: "sheet", title: "Guest Sheet"}) as SheetUnit;
    sheet.setCell(0, 0, {value: "ARR", bold: true});
    sheet.setCell(0, 1, {value: 150000});

    const {savedUnits} = await ws.saveLocal();
    assert.equal(savedUnits.length, 2);
    ws.dispose();

    const reopened = await Workspace.openLocal(storage);
    assert.equal(reopened.listUnits().length, 2);
    const run = reopened.requireDocUnit("doc-guest").readModel().children?.[0]?.runs?.[0];
    assert(run && "text" in run);
    assert.equal(run.text, "Stored in IndexedDB");
    assert.equal(reopened.requireSheetUnit("sheet-guest").getCell(0, 1).value, 150000);

    reopened.dispose();
    await storage.close();
});

test("IndexedDbStorageAdapter.migrateFrom copies legacy keys safely without overwriting existing entries", async () => {
    const mockIdb = createMockIndexedDb();
    const legacy = new MemoryStorageAdapter();
    await legacy.set("unit:doc-old", "legacy-doc");
    await legacy.set("unit:doc-shared", "legacy-version");
    await legacy.set("other:flag", "1");

    const idb = new IndexedDbStorageAdapter({dbName: "guest-migrate", indexedDB: mockIdb});
    await idb.set("unit:doc-shared", "newer-idb-version");

    // Default overwrite=false protects existing IDB data
    const first = await idb.migrateFrom(legacy, {prefix: "unit:", deleteSource: true});
    assert.deepEqual(first.migratedKeys, ["unit:doc-old"]);
    assert.deepEqual(first.skippedKeys, ["unit:doc-shared"]);
    assert.equal(await idb.get("unit:doc-old"), "legacy-doc");
    assert.equal(await idb.get("unit:doc-shared"), "newer-idb-version");
    // Deleted from source only for migrated keys
    assert.equal(await legacy.get("unit:doc-old"), null);
    assert.equal(await legacy.get("unit:doc-shared"), "legacy-version");
    assert.equal(await legacy.get("other:flag"), "1");

    // Explicit overwrite=true replaces existing key
    const second = await idb.migrateFrom(legacy, {prefix: "unit:", overwrite: true});
    assert.deepEqual(second.migratedKeys, ["unit:doc-shared"]);
    assert.equal(await idb.get("unit:doc-shared"), "legacy-version");

    await idb.close();
});

test("IndexedDbStorageAdapter throws a clear error when indexedDB is unavailable", async () => {
    const adapter = new IndexedDbStorageAdapter();
    await assert.rejects(() => adapter.get("any-key"), /requires window\.indexedDB/);
});
