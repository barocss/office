import type {SparseCellPatch} from "@barocss/doc-sync";
import type {SheetUnit} from "@barocss/office-core";
import {colIndexToLabel, parseCellRef} from "./formula.js";

// ── Minimal Pure-TS ZIP (STORE write + STORE/DEFLATE-RAW read) ───────────

const CRC32_TABLE = (() => {
    const table = new Uint32Array(256);
    for (let i = 0; i < 256; i++) {
        let c = i;
        for (let k = 0; k < 8; k++) {
            c = (c & 1) !== 0 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
        }
        table[i] = c >>> 0;
    }
    return table;
})();

function crc32(bytes: Uint8Array): number {
    let crc = 0xffffffff;
    for (let i = 0; i < bytes.length; i++) {
        crc = CRC32_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
    }
    return (crc ^ 0xffffffff) >>> 0;
}

function encodeUtf8(text: string): Uint8Array {
    return new TextEncoder().encode(text);
}

function decodeUtf8(bytes: Uint8Array): string {
    return new TextDecoder("utf-8").decode(bytes);
}

function createZipStore(entries: Array<{name: string; data: Uint8Array}>): Uint8Array {
    const localParts: Uint8Array[] = [];
    const centralParts: Uint8Array[] = [];
    let offset = 0;

    for (const entry of entries) {
        const nameBytes = encodeUtf8(entry.name);
        const data = entry.data;
        const crc = crc32(data);

        const local = new Uint8Array(30 + nameBytes.length + data.length);
        const lv = new DataView(local.buffer);
        lv.setUint32(0, 0x04034b50, true);
        lv.setUint16(4, 20, true);
        lv.setUint16(6, 0x0800, true);
        lv.setUint16(8, 0, true);
        lv.setUint32(14, crc, true);
        lv.setUint32(18, data.length, true);
        lv.setUint32(22, data.length, true);
        lv.setUint16(26, nameBytes.length, true);
        local.set(nameBytes, 30);
        local.set(data, 30 + nameBytes.length);
        localParts.push(local);

        const central = new Uint8Array(46 + nameBytes.length);
        const cv = new DataView(central.buffer);
        cv.setUint32(0, 0x02014b50, true);
        cv.setUint16(4, 20, true);
        cv.setUint16(6, 20, true);
        cv.setUint16(8, 0x0800, true);
        cv.setUint16(10, 0, true);
        cv.setUint32(16, crc, true);
        cv.setUint32(20, data.length, true);
        cv.setUint32(24, data.length, true);
        cv.setUint16(28, nameBytes.length, true);
        cv.setUint32(42, offset, true);
        central.set(nameBytes, 46);
        centralParts.push(central);

        offset += local.length;
    }

    const centralSize = centralParts.reduce((acc, p) => acc + p.length, 0);
    const eocd = new Uint8Array(22);
    const ev = new DataView(eocd.buffer);
    ev.setUint32(0, 0x06054b50, true);
    ev.setUint16(8, entries.length, true);
    ev.setUint16(10, entries.length, true);
    ev.setUint32(12, centralSize, true);
    ev.setUint32(16, offset, true);

    const out = new Uint8Array(offset + centralSize + eocd.length);
    let pos = 0;
    for (const part of localParts) { out.set(part, pos); pos += part.length; }
    for (const part of centralParts) { out.set(part, pos); pos += part.length; }
    out.set(eocd, pos);
    return out;
}

async function inflateRawBytes(compressed: Uint8Array): Promise<Uint8Array> {
    if (typeof DecompressionStream === "undefined") {
        throw new Error("DecompressionStream('deflate-raw') is not available");
    }
    const ds = new DecompressionStream("deflate-raw");
    const writer = ds.writable.getWriter();
    const copy = new Uint8Array(compressed.byteLength);
    copy.set(compressed);
    void writer.write(copy).then(() => writer.close());
    const chunks: Uint8Array[] = [];
    const reader = ds.readable.getReader();
    while (true) {
        const {done, value} = await reader.read();
        if (done) break;
        if (value) chunks.push(value);
    }
    const total = chunks.reduce((acc, c) => acc + c.length, 0);
    const out = new Uint8Array(total);
    let offset = 0;
    for (const c of chunks) { out.set(c, offset); offset += c.length; }
    return out;
}

async function readZipEntry(zip: Uint8Array, targetPath: string): Promise<Uint8Array | null> {
    const view = new DataView(zip.buffer, zip.byteOffset, zip.byteLength);
    let eocdOffset = -1;
    for (let i = zip.byteLength - 22; i >= Math.max(0, zip.byteLength - 65557); i--) {
        if (view.getUint32(i, true) === 0x06054b50) { eocdOffset = i; break; }
    }
    if (eocdOffset < 0) return null;

    const totalEntries = view.getUint16(eocdOffset + 10, true);
    let ptr = view.getUint32(eocdOffset + 16, true);
    const normalizedTarget = targetPath.replace(/^\/+/, "").toLowerCase();

    for (let i = 0; i < totalEntries; i++) {
        if (ptr + 46 > zip.byteLength || view.getUint32(ptr, true) !== 0x02014b50) break;
        const method = view.getUint16(ptr + 10, true);
        const compressedSize = view.getUint32(ptr + 20, true);
        const nameLen = view.getUint16(ptr + 28, true);
        const extraLen = view.getUint16(ptr + 30, true);
        const commentLen = view.getUint16(ptr + 32, true);
        const localHeaderOffset = view.getUint32(ptr + 42, true);
        const name = decodeUtf8(zip.subarray(ptr + 46, ptr + 46 + nameLen));

        if (name.replace(/^\/+/, "").toLowerCase() === normalizedTarget) {
            if (localHeaderOffset + 30 > zip.byteLength || view.getUint32(localHeaderOffset, true) !== 0x04034b50) {
                return null;
            }
            const lNameLen = view.getUint16(localHeaderOffset + 26, true);
            const lExtraLen = view.getUint16(localHeaderOffset + 28, true);
            const dataStart = localHeaderOffset + 30 + lNameLen + lExtraLen;
            const raw = zip.subarray(dataStart, dataStart + compressedSize);
            if (method === 0) return new Uint8Array(raw);
            if (method === 8) return await inflateRawBytes(raw);
            throw new Error(`Unsupported ZIP method: ${method}`);
        }
        ptr += 46 + nameLen + extraLen + commentLen;
    }
    return null;
}

// ── OpenXML XLSX Serializer (Multi-Sheet, Formulas, Merged Cells) ────────

function escapeXml(text: string): string {
    return text
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;")
        .replace(/'/g, "&apos;");
}

function unescapeXml(text: string): string {
    return text
        .replace(/&apos;/g, "'")
        .replace(/&quot;/g, '"')
        .replace(/&gt;/g, ">")
        .replace(/&lt;/g, "<")
        .replace(/&amp;/g, "&");
}

export interface WorkbookSheetExport {
    name: string;
    unit: SheetUnit;
}

function serializeWorksheetXml(unit: SheetUnit, maxRows?: number, maxCols?: number): string {
    const unitRows = Math.max(1, unit.rows ?? 1000);
    const unitCols = Math.max(1, unit.columns ?? 52);
    const rowCount = Math.max(1, Math.min(unitRows, maxRows ?? unitRows));
    const colCount = Math.max(1, Math.min(unitCols, maxCols ?? unitCols));
    const entries = unit.readRange({row: 0, column: 0, rowCount, columnCount: colCount, limit: 100_000});
    const byRow = new Map<number, typeof entries>();
    const merges: string[] = [];

    for (const e of entries) {
        if (typeof e.cell.mergedBy === "string" && e.cell.mergedBy) continue;
        const mr = Math.max(1, Number(e.cell.mergeRows ?? 1) || 1);
        const mc = Math.max(1, Number(e.cell.mergeCols ?? 1) || 1);
        if (mr > 1 || mc > 1) {
            const startRef = `${colIndexToLabel(e.column)}${e.row + 1}`;
            const endRef = `${colIndexToLabel(e.column + mc - 1)}${e.row + mr}`;
            merges.push(`<mergeCell ref="${startRef}:${endRef}"/>`);
        }
        const list = byRow.get(e.row) ?? [];
        list.push(e);
        byRow.set(e.row, list);
    }

    const rowNumbers = [...byRow.keys()].sort((a, b) => a - b);
    const rowsXml = rowNumbers
        .map(r => {
            const cells = (byRow.get(r) ?? []).sort((a, b) => a.column - b.column);
            const cellsXml = cells
                .map(e => {
                    const ref = `${colIndexToLabel(e.column)}${e.row + 1}`;
                    const formula = typeof e.cell.formula === "string" && e.cell.formula.trim().startsWith("=")
                        ? e.cell.formula.trim().slice(1)
                        : "";
                    const val = e.cell.value;
                    if (formula) {
                        if (typeof val === "number" && Number.isFinite(val)) {
                            return `<c r="${ref}"><f>${escapeXml(formula)}</f><v>${val}</v></c>`;
                        }
                        if (typeof val === "boolean") {
                            return `<c r="${ref}" t="b"><f>${escapeXml(formula)}</f><v>${val ? 1 : 0}</v></c>`;
                        }
                        if (typeof val === "string" && val !== "") {
                            return `<c r="${ref}" t="str"><f>${escapeXml(formula)}</f><v>${escapeXml(val)}</v></c>`;
                        }
                        return `<c r="${ref}"><f>${escapeXml(formula)}</f></c>`;
                    }
                    if (typeof val === "number" && Number.isFinite(val)) {
                        return `<c r="${ref}"><v>${val}</v></c>`;
                    }
                    if (typeof val === "boolean") {
                        return `<c r="${ref}" t="b"><v>${val ? 1 : 0}</v></c>`;
                    }
                    if (val !== null && val !== undefined && String(val) !== "") {
                        return `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${escapeXml(String(val))}</t></is></c>`;
                    }
                    return "";
                })
                .filter(Boolean)
                .join("");
            return cellsXml ? `<row r="${r + 1}">${cellsXml}</row>` : "";
        })
        .filter(Boolean)
        .join("");

    const mergeXml = merges.length > 0 ? `<mergeCells count="${merges.length}">${merges.join("")}</mergeCells>` : "";
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>${rowsXml}</sheetData>${mergeXml}
</worksheet>`;
}

/**
 * Exports one or more SheetUnits into a valid OpenXML `.xlsx` binary archive (Uint8Array).
 */
export function sheetsToXlsxBytes(sheets: readonly WorkbookSheetExport[]): Uint8Array {
    const safeSheets = sheets.length > 0 ? sheets : [];
    const sheetOverrides = safeSheets
        .map((_, idx) => `  <Override PartName="/xl/worksheets/sheet${idx + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`)
        .join("\n");

    const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
${sheetOverrides}
</Types>`;

    const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`;

    const wbRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
${safeSheets
    .map(
        (_, idx) =>
            `  <Relationship Id="rId${idx + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${idx + 1}.xml"/>`,
    )
    .join("\n")}
</Relationships>`;

    const workbookXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
${safeSheets
    .map((s, idx) => `    <sheet name="${escapeXml(s.name.slice(0, 31) || `Sheet${idx + 1}`)}" sheetId="${idx + 1}" r:id="rId${idx + 1}"/>`)
    .join("\n")}
  </sheets>
</workbook>`;

    const entries: Array<{name: string; data: Uint8Array}> = [
        {name: "[Content_Types].xml", data: encodeUtf8(contentTypes)},
        {name: "_rels/.rels", data: encodeUtf8(rootRels)},
        {name: "xl/workbook.xml", data: encodeUtf8(workbookXml)},
        {name: "xl/_rels/workbook.xml.rels", data: encodeUtf8(wbRels)},
    ];

    safeSheets.forEach((s, idx) => {
        entries.push({
            name: `xl/worksheets/sheet${idx + 1}.xml`,
            data: encodeUtf8(serializeWorksheetXml(s.unit)),
        });
    });

    return createZipStore(entries);
}

// ── OpenXML XLSX Parser ──────────────────────────────────────────────────

export interface ParsedXlsxCell {
    row: number;
    col: number;
    patch: SparseCellPatch;
}

export interface ParsedXlsxSheet {
    name: string;
    cells: ParsedXlsxCell[];
}

function parseSharedStrings(xml: string): string[] {
    const strings: string[] = [];
    const siRe = /<si\b[^>]*>([\s\S]*?)<\/si>/g;
    let m: RegExpExecArray | null;
    while ((m = siRe.exec(xml)) !== null) {
        let combined = "";
        const tRe = /<t\b[^>]*>([\s\S]*?)<\/t>/g;
        let tm: RegExpExecArray | null;
        while ((tm = tRe.exec(m[1])) !== null) combined += unescapeXml(tm[1]);
        strings.push(combined);
    }
    return strings;
}

function decodeScalarValue(cType: string, rawVal: string, sharedStrings: readonly string[]): string | number | boolean {
    if (cType === "s") return sharedStrings[Number(rawVal)] ?? "";
    if (cType === "b") return rawVal === "1" || rawVal.toLowerCase() === "true";
    if (cType === "str" || cType === "e") return rawVal;
    const num = Number(rawVal);
    return rawVal !== "" && Number.isFinite(num) ? num : rawVal;
}

function parseWorksheetXml(xml: string, sharedStrings: readonly string[]): ParsedXlsxCell[] {
    const byKey = new Map<string, ParsedXlsxCell>();
    const upsertPatch = (row: number, col: number, nextPatch: SparseCellPatch) => {
        const key = `${row}:${col}`;
        const existing = byKey.get(key);
        if (existing) {
            existing.patch = {...existing.patch, ...nextPatch};
        } else {
            byKey.set(key, {row, col, patch: {...nextPatch}});
        }
    };

    const cellRe = /<c\b([^>]*)>([\s\S]*?)<\/c>/g;
    let cm: RegExpExecArray | null;
    while ((cm = cellRe.exec(xml)) !== null) {
        const attrs = cm[1];
        const inner = cm[2];
        const refM = /\br="([A-Za-z]+\d+)"/.exec(attrs);
        if (!refM) continue;
        const coord = parseCellRef(refM[1]);
        if (!coord) continue;

        const typeM = /\bt="([^"]+)"/.exec(attrs);
        const cType = typeM?.[1] ?? "";
        const fM = /<f\b[^>]*>([\s\S]*?)<\/f>/.exec(inner);
        const vM = /<v\b[^>]*>([\s\S]*?)<\/v>/.exec(inner);

        if (fM) {
            const cachedVal = vM ? decodeScalarValue(cType, unescapeXml(vM[1]), sharedStrings) : null;
            upsertPatch(coord.row, coord.col, {
                formula: `=${unescapeXml(fM[1])}`,
                value: cachedVal,
            });
            continue;
        }

        if (cType === "inlineStr") {
            const tRe = /<t\b[^>]*>([\s\S]*?)<\/t>/g;
            let combined = "";
            let tm: RegExpExecArray | null;
            while ((tm = tRe.exec(inner)) !== null) combined += unescapeXml(tm[1]);
            upsertPatch(coord.row, coord.col, {formula: "", value: combined});
            continue;
        }

        if (!vM) continue;
        const rawVal = unescapeXml(vM[1]);
        upsertPatch(coord.row, coord.col, {
            formula: "",
            value: decodeScalarValue(cType, rawVal, sharedStrings),
        });
    }

    // Parse merged cell ranges (<mergeCell ref="A1:B2"/>) and coalesce anchor patch
    const mergeRe = /<mergeCell\b[^>]*ref="([A-Za-z]+\d+):([A-Za-z]+\d+)"/g;
    let mm: RegExpExecArray | null;
    while ((mm = mergeRe.exec(xml)) !== null) {
        const s = parseCellRef(mm[1]);
        const e = parseCellRef(mm[2]);
        if (!s || !e) continue;
        const r0 = Math.min(s.row, e.row);
        const r1 = Math.max(s.row, e.row);
        const c0 = Math.min(s.col, e.col);
        const c1 = Math.max(s.col, e.col);
        upsertPatch(r0, c0, {mergeRows: r1 - r0 + 1, mergeCols: c1 - c0 + 1, mergedBy: ""});
        for (let r = r0; r <= r1; r++) {
            for (let c = c0; c <= c1; c++) {
                if (r === r0 && c === c0) continue;
                upsertPatch(r, c, {mergedBy: `${r0}:${c0}`, value: null, formula: ""});
            }
        }
    }

    return [...byKey.values()];
}

function resolveXlRelTarget(target: string): string {
    const trimmed = target.trim();
    if (trimmed.startsWith("/")) return trimmed.replace(/^\/+/, "");
    if (trimmed.toLowerCase().startsWith("xl/")) return trimmed;
    return `xl/${trimmed.replace(/^\.\//, "")}`;
}

/**
 * Parses all worksheets (names + cell patches) in workbook order from an OpenXML `.xlsx` archive.
 */
export async function xlsxBytesToWorkbook(bytes: Uint8Array): Promise<ParsedXlsxSheet[]> {
    const ssBytes = await readZipEntry(bytes, "xl/sharedStrings.xml");
    const sharedStrings = ssBytes ? parseSharedStrings(decodeUtf8(ssBytes)) : [];

    const wbBytes = await readZipEntry(bytes, "xl/workbook.xml");
    const wbRelsBytes = await readZipEntry(bytes, "xl/_rels/workbook.xml.rels");

    const relTargets = new Map<string, string>();
    if (wbRelsBytes) {
        const relXml = decodeUtf8(wbRelsBytes);
        for (const rm of relXml.matchAll(/<Relationship\b([^>]*)\/?>/g)) {
            const idM = /\bId="([^"]+)"/.exec(rm[1]);
            const targetM = /\bTarget="([^"]+)"/.exec(rm[1]);
            if (idM && targetM) relTargets.set(idM[1], resolveXlRelTarget(targetM[1]));
        }
    }

    const sheets: ParsedXlsxSheet[] = [];
    if (wbBytes) {
        const wbXml = decodeUtf8(wbBytes);
        let idx = 0;
        for (const sm of wbXml.matchAll(/<sheet\b([^>]*)\/?>/g)) {
            idx++;
            const nameM = /\bname="([^"]*)"/.exec(sm[1]);
            const ridM = /\br:id="([^"]+)"/.exec(sm[1]);
            const name = nameM ? unescapeXml(nameM[1]) : `Sheet${idx}`;
            const relPath = (ridM ? relTargets.get(ridM[1]) : undefined) ?? `xl/worksheets/sheet${idx}.xml`;
            const wsBytes = await readZipEntry(bytes, relPath);
            if (!wsBytes) continue;
            sheets.push({
                name,
                cells: parseWorksheetXml(decodeUtf8(wsBytes), sharedStrings),
            });
        }
    }

    if (sheets.length === 0) {
        const fallback = await readZipEntry(bytes, "xl/worksheets/sheet1.xml");
        if (!fallback) throw new Error("Invalid .xlsx archive: missing xl/worksheets/sheet1.xml");
        sheets.push({
            name: "Sheet1",
            cells: parseWorksheetXml(decodeUtf8(fallback), sharedStrings),
        });
    }

    return sheets;
}

/**
 * Imports a worksheet (defaults to index 0) of an OpenXML `.xlsx` binary archive into SheetUnit cell patches.
 */
export async function xlsxBytesToCellPatches(bytes: Uint8Array, sheetIndex = 0): Promise<ParsedXlsxCell[]> {
    const workbook = await xlsxBytesToWorkbook(bytes);
    const target = workbook[sheetIndex];
    if (!target) {
        throw new Error(`Worksheet index ${sheetIndex} out of range (sheets: ${workbook.length})`);
    }
    return target.cells;
}
