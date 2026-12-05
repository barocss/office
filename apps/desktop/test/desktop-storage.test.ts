import assert from "node:assert/strict";
import test from "node:test";
import {DocUnit, SheetUnit, Workspace} from "@barocss/office-core";
import {
    OfflineSyncQueue,
    TauriFsStorageAdapter,
    createDesktopStorageAdapter,
} from "../src/fs-storage.ts";
import type {TauriInvokeFn} from "../src/fs-storage.ts";

function createMockTauriInvoke(): {invoke: TauriInvokeFn; store: Map<string, string>} {
    const store = new Map<string, string>();
    const invoke: TauriInvokeFn = async <T = unknown>(
        command: string,
        args: Record<string, unknown> = {},
    ): Promise<T> => {
        if (command === "office_kv_get") {
            return (store.get(String(args.key)) ?? null) as T;
        }
        if (command === "office_kv_set") {
            store.set(String(args.key), String(args.value));
            return undefined as T;
        }
        if (command === "office_kv_delete") {
            store.delete(String(args.key));
            return undefined as T;
        }
        if (command === "office_kv_list_keys") {
            const prefix = String(args.prefix ?? "");
            return [...store.keys()].filter(k => k.startsWith(prefix)).sort() as T;
        }
        throw new Error(`Unknown Tauri command: ${command}`);
    };
    return {invoke, store};
}

test("TauriFsStorageAdapter supports CRUD, namespace isolation, and Workspace round-trip persistence", async () => {
    const {invoke} = createMockTauriInvoke();
    const storageA = new TauriFsStorageAdapter({namespace: "ws-a:", invoke});
    const storageB = new TauriFsStorageAdapter({namespace: "ws-b:", invoke});

    await storageA.set("unit:doc-1", "{\"hello\":\"desktop\"}");
    await storageB.set("unit:doc-1", "{\"hello\":\"other\"}");
    assert.equal(await storageA.get("unit:doc-1"), "{\"hello\":\"desktop\"}");
    assert.equal(await storageB.get("unit:doc-1"), "{\"hello\":\"other\"}");
    assert.deepEqual(await storageA.listKeys("unit:"), ["unit:doc-1"]);

    const ws = new Workspace({actor: "desktop-user", storage: storageA});
    const doc = ws.createUnit({id: "doc-desktop", kind: "doc", title: "Offline Note"}) as DocUnit;
    doc.edit([{op: "insert", at: [0, 0], content: "Saved via Tauri FS"}]);
    const sheet = ws.createUnit({id: "sheet-desktop", kind: "sheet", title: "Budget"}) as SheetUnit;
    sheet.setCell(0, 0, {value: "Total"});
    sheet.setCell(0, 1, {value: 42000});

    const {savedUnits} = await ws.saveLocal();
    assert.equal(savedUnits.length, 2);
    ws.dispose();

    const reopened = await Workspace.openLocal(storageA);
    assert.equal(reopened.listUnits().length, 2);
    const run = reopened.requireDocUnit("doc-desktop").readModel().children?.[0]?.runs?.[0];
    assert(run && "text" in run);
    assert.equal(run.text, "Saved via Tauri FS");
    assert.equal(reopened.requireSheetUnit("sheet-desktop").getCell(0, 1).value, 42000);
    reopened.dispose();
});

test("OfflineSyncQueue preserves FIFO ordering on partial failure and flushes cleanly on retry", async () => {
    const {invoke} = createMockTauriInvoke();
    const storage = createDesktopStorageAdapter("ws-offline", invoke);
    const queue = new OfflineSyncQueue(storage);

    await queue.enqueue({
        id: "m1",
        workspaceId: "ws-offline",
        unitId: "doc-1",
        endpoint: "/api/w/ws-offline/docs/doc-1/changes",
        payload: {seq: 1},
    });
    await queue.enqueue({
        id: "m2",
        workspaceId: "ws-offline",
        unitId: "doc-1",
        endpoint: "/api/w/ws-offline/docs/doc-1/changes",
        payload: {seq: 2},
    });
    await queue.enqueue({
        id: "m3",
        workspaceId: "ws-offline",
        unitId: "doc-1",
        endpoint: "/api/w/ws-offline/docs/doc-1/changes",
        payload: {seq: 3},
    });

    const sentFirst: string[] = [];
    const firstPass = await queue.flush(async m => {
        if (m.id === "m2") return false;
        sentFirst.push(m.id);
        return true;
    });
    assert.deepEqual(sentFirst, ["m1"]);
    assert.equal(firstPass.flushed, 1);
    assert.equal(firstPass.remaining, 2);
    assert.deepEqual(firstPass.failedIds, ["m2"]);

    const remainingAfterFirst = await queue.list();
    assert.deepEqual(
        remainingAfterFirst.map(m => m.id),
        ["m2", "m3"],
    );
    assert.equal(remainingAfterFirst[0]?.attempts, 1);

    const sentSecond: string[] = [];
    const secondPass = await queue.flush(async m => {
        sentSecond.push(m.id);
        return true;
    });
    assert.deepEqual(sentSecond, ["m2", "m3"]);
    assert.equal(secondPass.flushed, 2);
    assert.equal(secondPass.remaining, 0);
    assert.deepEqual(await queue.list(), []);
});
