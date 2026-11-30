import fs from "node:fs";
import path from "node:path";
import {StructuralSheet} from "@barocss/doc-sync";
import type {StructuralSheetOp} from "@barocss/doc-sync";
import {OFFICE_SHEET_SCHEMA} from "@barocss/office-schemas";

export interface SheetRoom {
    readonly id: string;
    readonly sheet: StructuralSheet;
    readonly opsLog: StructuralSheetOp[];
    readonly listeners: Set<(ops: StructuralSheetOp[]) => void>;
}

function safeFileName(id: string): string {
    return id.replace(/[^a-zA-Z0-9._-]/g, "_");
}

/**
 * Durable JSONL store and SSE broadcaster for StructuralSheet CRDT operations.
 */
export class DurableSheetStore {
    private readonly dir: string | null;
    private readonly rooms = new Map<string, SheetRoom>();

    constructor(dir: string | null = null) {
        this.dir = dir;
        if (dir) fs.mkdirSync(dir, {recursive: true});
    }

    getOrCreate(sheetId: string): SheetRoom {
        const existing = this.rooms.get(sheetId);
        if (existing) return existing;

        const sheet = new StructuralSheet({
            actor: "~server",
            sheetId,
            rows: 1000,
            columns: 52,
            schema: OFFICE_SHEET_SCHEMA,
        });
        const opsLog: StructuralSheetOp[] = [];
        const file = this.dir ? path.join(this.dir, `sheet_${safeFileName(sheetId)}.jsonl`) : null;

        if (file && fs.existsSync(file)) {
            const lines = fs.readFileSync(file, "utf8").split("\n").filter(Boolean);
            for (const line of lines) {
                try {
                    const ops = JSON.parse(line) as StructuralSheetOp[];
                    sheet.receive(ops);
                    opsLog.push(...ops);
                } catch {
                    // Skip legacy ops from previous schema versions cleanly
                }
            }
        }

        const room: SheetRoom = {id: sheetId, sheet, opsLog, listeners: new Set()};
        this.rooms.set(sheetId, room);
        return room;
    }

    submitOps(sheetId: string, ops: StructuralSheetOp[]): {accepted: number} {
        const room = this.getOrCreate(sheetId);
        if (!Array.isArray(ops) || ops.length === 0) return {accepted: 0};
        room.sheet.receive(ops);
        room.opsLog.push(...ops);

        if (this.dir) {
            const file = path.join(this.dir, `sheet_${safeFileName(sheetId)}.jsonl`);
            fs.appendFileSync(file, `${JSON.stringify(ops)}\n`, "utf8");
        }
        for (const listener of room.listeners) {
            listener(ops);
        }
        return {accepted: ops.length};
    }

    listSheetIds(): string[] {
        const ids = new Set<string>(this.rooms.keys());
        if (this.dir && fs.existsSync(this.dir)) {
            for (const entry of fs.readdirSync(this.dir)) {
                if (entry.startsWith("sheet_") && entry.endsWith(".jsonl")) {
                    ids.add(entry.slice("sheet_".length, -".jsonl".length));
                }
            }
        }
        return [...ids].sort();
    }
}
