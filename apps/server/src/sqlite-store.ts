import fs from "node:fs";
import {createRequire} from "node:module";
import path from "node:path";

export type StorageMode = "json" | "sqlite";

export interface WorkspaceRecord {
    id: string;
    name: string;
    createdAt: string;
}

export interface StoreBackendOptions {
    sqliteStore?: SqliteWorkspaceStore;
    workspaceId?: string;
}

interface SqliteRunResult {
    changes: number | bigint;
    lastInsertRowid: number | bigint;
}

interface SqliteStatementLike {
    run(...params: unknown[]): SqliteRunResult;
    get(...params: unknown[]): Record<string, unknown> | undefined;
    all(...params: unknown[]): Array<Record<string, unknown>>;
}

interface SqliteDatabaseLike {
    exec(sql: string): void;
    prepare(sql: string): SqliteStatementLike;
    close(): void;
}

interface SqliteModuleLike {
    DatabaseSync: new (location: string) => SqliteDatabaseLike;
}

const nodeRequire = createRequire(import.meta.url);

function loadNodeSqlite(): SqliteModuleLike {
    return nodeRequire("node:sqlite") as SqliteModuleLike;
}

/**
 * Zero-dependency SQLite persistence adapter built on Node's built-in `node:sqlite` (`DatabaseSync`).
 * Stores tenant workspaces and namespaced JSON blobs atomically inside `office.sqlite`.
 */
export class SqliteWorkspaceStore {
    readonly dbPath: string;
    private readonly db: SqliteDatabaseLike;
    private closed = false;

    private readonly stmtListWorkspaces: SqliteStatementLike;
    private readonly stmtGetWorkspace: SqliteStatementLike;
    private readonly stmtInsertWorkspace: SqliteStatementLike;
    private readonly stmtDeleteWorkspace: SqliteStatementLike;
    private readonly stmtDeleteWorkspaceBlobs: SqliteStatementLike;
    private readonly stmtGetBlob: SqliteStatementLike;
    private readonly stmtSetBlob: SqliteStatementLike;
    private readonly stmtListBlobs: SqliteStatementLike;
    private readonly stmtListBlobKeys: SqliteStatementLike;
    private readonly stmtDeleteBlob: SqliteStatementLike;

    constructor(dataDir: string | null = null, options: {filename?: string} = {}) {
        if (dataDir) {
            fs.mkdirSync(dataDir, {recursive: true});
            this.dbPath = path.join(dataDir, options.filename ?? "office.sqlite");
        } else {
            this.dbPath = ":memory:";
        }

        const {DatabaseSync} = loadNodeSqlite();
        this.db = new DatabaseSync(this.dbPath);

        if (this.dbPath !== ":memory:") {
            this.db.exec("PRAGMA journal_mode = WAL;");
        }
        this.db.exec("PRAGMA synchronous = NORMAL;");
        this.db.exec(`
            CREATE TABLE IF NOT EXISTS workspaces (
                id TEXT PRIMARY KEY,
                name TEXT NOT NULL,
                created_at TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS kv_blobs (
                workspace_id TEXT NOT NULL,
                namespace TEXT NOT NULL,
                key TEXT NOT NULL,
                value_json TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                PRIMARY KEY (workspace_id, namespace, key)
            );
        `);

        this.stmtListWorkspaces = this.db.prepare(
            "SELECT id, name, created_at FROM workspaces ORDER BY CASE WHEN id = 'default' THEN 0 ELSE 1 END, created_at ASC, id ASC",
        );
        this.stmtGetWorkspace = this.db.prepare(
            "SELECT id, name, created_at FROM workspaces WHERE id = ?",
        );
        this.stmtInsertWorkspace = this.db.prepare(
            "INSERT OR IGNORE INTO workspaces (id, name, created_at) VALUES (?, ?, ?)",
        );
        this.stmtDeleteWorkspace = this.db.prepare(
            "DELETE FROM workspaces WHERE id = ?",
        );
        this.stmtDeleteWorkspaceBlobs = this.db.prepare(
            "DELETE FROM kv_blobs WHERE workspace_id = ?",
        );
        this.stmtGetBlob = this.db.prepare(
            "SELECT value_json FROM kv_blobs WHERE workspace_id = ? AND namespace = ? AND key = ?",
        );
        this.stmtSetBlob = this.db.prepare(`
            INSERT INTO kv_blobs (workspace_id, namespace, key, value_json, updated_at)
            VALUES (?, ?, ?, ?, ?)
            ON CONFLICT(workspace_id, namespace, key)
            DO UPDATE SET value_json = excluded.value_json, updated_at = excluded.updated_at
        `);
        this.stmtListBlobs = this.db.prepare(
            "SELECT key, value_json FROM kv_blobs WHERE workspace_id = ? AND namespace = ? ORDER BY key ASC",
        );
        this.stmtListBlobKeys = this.db.prepare(
            "SELECT key FROM kv_blobs WHERE workspace_id = ? AND namespace = ? ORDER BY key ASC",
        );
        this.stmtDeleteBlob = this.db.prepare(
            "DELETE FROM kv_blobs WHERE workspace_id = ? AND namespace = ? AND key = ?",
        );

        this.ensureWorkspace("default", "Default Workspace");
    }

    listWorkspaces(): WorkspaceRecord[] {
        const rows = this.stmtListWorkspaces.all();
        return rows.map(row => ({
            id: String(row.id),
            name: String(row.name),
            createdAt: String(row.created_at),
        }));
    }

    getWorkspace(id: string): WorkspaceRecord | null {
        const row = this.stmtGetWorkspace.get(id);
        if (!row) return null;
        return {
            id: String(row.id),
            name: String(row.name),
            createdAt: String(row.created_at),
        };
    }

    ensureWorkspace(id: string, name?: string): WorkspaceRecord {
        const existing = this.getWorkspace(id);
        if (existing) return existing;
        const wsName = name && name.trim() ? name.trim() : id === "default" ? "Default Workspace" : id;
        const createdAt = new Date().toISOString();
        this.stmtInsertWorkspace.run(id, wsName, createdAt);
        return this.getWorkspace(id) ?? {id, name: wsName, createdAt};
    }

    deleteWorkspace(id: string): boolean {
        this.db.exec("BEGIN");
        try {
            this.stmtDeleteWorkspaceBlobs.run(id);
            const result = this.stmtDeleteWorkspace.run(id);
            this.db.exec("COMMIT");
            return Number(result.changes) > 0;
        } catch (error) {
            this.db.exec("ROLLBACK");
            throw error;
        }
    }

    getBlob<T>(workspaceId: string, namespace: string, key: string): T | null {
        const row = this.stmtGetBlob.get(workspaceId, namespace, key);
        if (!row) return null;
        return JSON.parse(String(row.value_json)) as T;
    }

    setBlob(workspaceId: string, namespace: string, key: string, value: unknown): void {
        const updatedAt = new Date().toISOString();
        this.stmtSetBlob.run(workspaceId, namespace, key, JSON.stringify(value), updatedAt);
    }

    listBlobs<T>(workspaceId: string, namespace: string): Array<{key: string; value: T}> {
        const rows = this.stmtListBlobs.all(workspaceId, namespace);
        return rows.map(row => ({
            key: String(row.key),
            value: JSON.parse(String(row.value_json)) as T,
        }));
    }

    listBlobKeys(workspaceId: string, namespace: string): string[] {
        const rows = this.stmtListBlobKeys.all(workspaceId, namespace);
        return rows.map(row => String(row.key));
    }

    deleteBlob(workspaceId: string, namespace: string, key: string): void {
        this.stmtDeleteBlob.run(workspaceId, namespace, key);
    }

    close(): void {
        if (this.closed) return;
        this.closed = true;
        this.db.close();
    }
}
