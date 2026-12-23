import type {Marks, NodeJSON, Run} from "@barocss/doc-sync";
import {extractNodeText} from "./diff.js";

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
        lv.setUint32(0, 0x04034b50, true); // Local file header signature
        lv.setUint16(4, 20, true); // Version needed
        lv.setUint16(6, 0x0800, true); // UTF-8 filename flag
        lv.setUint16(8, 0, true); // Compression: STORE
        lv.setUint16(10, 0, true); // Mod time
        lv.setUint16(12, 0, true); // Mod date
        lv.setUint32(14, crc, true);
        lv.setUint32(18, data.length, true);
        lv.setUint32(22, data.length, true);
        lv.setUint16(26, nameBytes.length, true);
        lv.setUint16(28, 0, true);
        local.set(nameBytes, 30);
        local.set(data, 30 + nameBytes.length);
        localParts.push(local);

        const central = new Uint8Array(46 + nameBytes.length);
        const cv = new DataView(central.buffer);
        cv.setUint32(0, 0x02014b50, true); // Central directory signature
        cv.setUint16(4, 20, true); // Version made by
        cv.setUint16(6, 20, true); // Version needed
        cv.setUint16(8, 0x0800, true); // UTF-8 flag
        cv.setUint16(10, 0, true); // Compression: STORE
        cv.setUint16(12, 0, true);
        cv.setUint16(14, 0, true);
        cv.setUint32(16, crc, true);
        cv.setUint32(20, data.length, true);
        cv.setUint32(24, data.length, true);
        cv.setUint16(28, nameBytes.length, true);
        cv.setUint16(30, 0, true);
        cv.setUint16(32, 0, true);
        cv.setUint16(34, 0, true);
        cv.setUint16(36, 0, true);
        cv.setUint32(38, 0, true);
        cv.setUint32(42, offset, true);
        central.set(nameBytes, 46);
        centralParts.push(central);

        offset += local.length;
    }

    const centralSize = centralParts.reduce((acc, p) => acc + p.length, 0);
    const eocd = new Uint8Array(22);
    const ev = new DataView(eocd.buffer);
    ev.setUint32(0, 0x06054b50, true); // EOCD signature
    ev.setUint16(4, 0, true);
    ev.setUint16(6, 0, true);
    ev.setUint16(8, entries.length, true);
    ev.setUint16(10, entries.length, true);
    ev.setUint32(12, centralSize, true);
    ev.setUint32(16, offset, true);
    ev.setUint16(20, 0, true);

    const out = new Uint8Array(offset + centralSize + eocd.length);
    let pos = 0;
    for (const part of localParts) {
        out.set(part, pos);
        pos += part.length;
    }
    for (const part of centralParts) {
        out.set(part, pos);
        pos += part.length;
    }
    out.set(eocd, pos);
    return out;
}

async function inflateRawBytes(compressed: Uint8Array): Promise<Uint8Array> {
    if (typeof DecompressionStream !== "undefined") {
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
        for (const c of chunks) {
            out.set(c, offset);
            offset += c.length;
        }
        return out;
    }
    throw new Error("DecompressionStream('deflate-raw') is not available in this runtime");
}

async function readZipEntry(zip: Uint8Array, targetPath: string): Promise<Uint8Array | null> {
    const view = new DataView(zip.buffer, zip.byteOffset, zip.byteLength);
    let eocdOffset = -1;
    for (let i = zip.byteLength - 22; i >= Math.max(0, zip.byteLength - 65557); i--) {
        if (view.getUint32(i, true) === 0x06054b50) {
            eocdOffset = i;
            break;
        }
    }
    if (eocdOffset < 0) return null;

    const totalEntries = view.getUint16(eocdOffset + 10, true);
    let ptr = view.getUint32(eocdOffset + 16, true);
    const normalizedTarget = targetPath.toLowerCase();

    for (let i = 0; i < totalEntries; i++) {
        if (ptr + 46 > zip.byteLength || view.getUint32(ptr, true) !== 0x02014b50) break;
        const method = view.getUint16(ptr + 10, true);
        const compressedSize = view.getUint32(ptr + 20, true);
        const nameLen = view.getUint16(ptr + 28, true);
        const extraLen = view.getUint16(ptr + 30, true);
        const commentLen = view.getUint16(ptr + 32, true);
        const localHeaderOffset = view.getUint32(ptr + 42, true);
        const name = decodeUtf8(zip.subarray(ptr + 46, ptr + 46 + nameLen));

        if (name.toLowerCase() === normalizedTarget) {
            if (localHeaderOffset + 30 > zip.byteLength || view.getUint32(localHeaderOffset, true) !== 0x04034b50) {
                return null;
            }
            const lNameLen = view.getUint16(localHeaderOffset + 26, true);
            const lExtraLen = view.getUint16(localHeaderOffset + 28, true);
            const dataStart = localHeaderOffset + 30 + lNameLen + lExtraLen;
            const raw = zip.subarray(dataStart, dataStart + compressedSize);
            if (method === 0) return new Uint8Array(raw);
            if (method === 8) return await inflateRawBytes(raw);
            throw new Error(`Unsupported ZIP compression method: ${method}`);
        }

        ptr += 46 + nameLen + extraLen + commentLen;
    }
    return null;
}

// ── OpenXML DOCX Serializer ──────────────────────────────────────────────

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

interface DocxSerializerContext {
    registerHyperlink(url: string): string;
}

function serializeRunsToOoxml(
    runs: readonly Run[] | undefined,
    ctx: DocxSerializerContext,
    insideHyperlink = false,
): string {
    if (!runs?.length) return "";
    return runs
        .map(run => {
            if (!("text" in run)) {
                if (run.type === "link") {
                    const url = typeof run.attrs?.url === "string" ? run.attrs.url.trim() : "";
                    const innerRuns = (run as {runs?: readonly Run[]}).runs;
                    if (url && /^https?:\/\/\S+$/.test(url) && !insideHyperlink) {
                        const rId = ctx.registerHyperlink(url);
                        const innerXml = serializeRunsToOoxml(innerRuns, ctx, true);
                        return innerXml ? `<w:hyperlink r:id="${rId}">${innerXml}</w:hyperlink>` : "";
                    }
                    return serializeRunsToOoxml(innerRuns, ctx, insideHyperlink);
                }
                if (run.type === "mention") {
                    const label = typeof run.attrs?.label === "string" ? run.attrs.label : "mention";
                    return `<w:r><w:rPr><w:b/><w:color w:val="2563EB"/></w:rPr><w:t xml:space="preserve">@${escapeXml(label)}</w:t></w:r>`;
                }
                if (run.type === "footnote") {
                    const note = typeof run.attrs?.content === "string" ? run.attrs.content : "";
                    return `<w:r><w:rPr><w:vertAlign w:val="superscript"/><w:color w:val="2563EB"/></w:rPr><w:t xml:space="preserve">[${escapeXml(note)}]</w:t></w:r>`;
                }
                if (run.type === "binding") {
                    const cached = typeof run.attrs?.cachedValue === "string" && run.attrs.cachedValue ? run.attrs.cachedValue : "";
                    const unitId = typeof run.attrs?.unitId === "string" ? run.attrs.unitId : "";
                    const ref = typeof run.attrs?.ref === "string" ? run.attrs.ref : "A1";
                    const label = cached || (unitId ? `{{${unitId}!${ref}}}` : `{{${ref}}}`);
                    return `<w:r><w:rPr><w:b/><w:color w:val="059669"/></w:rPr><w:t xml:space="preserve">${escapeXml(label)}</w:t></w:r>`;
                }
                if (run.type === "inline-image") {
                    const alt = typeof run.attrs?.alt === "string" && run.attrs.alt ? run.attrs.alt : "Image";
                    const src = typeof run.attrs?.src === "string" && run.attrs.src ? ` (${run.attrs.src})` : "";
                    return `<w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">[Image: ${escapeXml(alt + src)}]</w:t></w:r>`;
                }
                return "";
            }
            const m = run.marks ?? {};
            if (m.suggestion === "delete") return "";
            const linkUrl = !insideHyperlink && typeof m.link === "string" && /^https?:\/\/\S+$/.test(m.link.trim())
                ? m.link.trim()
                : "";
            const rPr: string[] = [];
            if (m.bold) rPr.push("<w:b/>");
            if (m.italic) rPr.push("<w:i/>");
            if (m.underline) rPr.push('<w:u w:val="single"/>');
            if (m.strike) rPr.push("<w:strike/>");
            if (m.superscript) rPr.push('<w:vertAlign w:val="superscript"/>');
            if (m.subscript) rPr.push('<w:vertAlign w:val="subscript"/>');
            if (typeof m.color === "string" && /^#[0-9a-fA-F]{6}$/.test(m.color)) {
                rPr.push(`<w:color w:val="${m.color.slice(1).toUpperCase()}"/>`);
            }
            if (typeof m.fontSize === "number" && m.fontSize >= 8 && m.fontSize <= 96) {
                rPr.push(`<w:sz w:val="${Math.round(m.fontSize * 2)}"/>`);
            }
            if (typeof m.fontFamily === "string" && m.fontFamily) {
                const primary = m.fontFamily.split(",")[0].replace(/['"]/g, "").trim();
                if (primary) {
                    rPr.push(`<w:rFonts w:ascii="${escapeXml(primary)}" w:hAnsi="${escapeXml(primary)}"/>`);
                }
            }
            if (m.code) {
                rPr.push('<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/>');
            }
            const prXml = rPr.length > 0 ? `<w:rPr>${rPr.join("")}</w:rPr>` : "";
            const runXml = `<w:r>${prXml}<w:t xml:space="preserve">${escapeXml(run.text)}</w:t></w:r>`;
            if (linkUrl) {
                const rId = ctx.registerHyperlink(linkUrl);
                return `<w:hyperlink r:id="${rId}">${runXml}</w:hyperlink>`;
            }
            return runXml;
        })
        .join("");
}

function serializeBlockToOoxml(node: NodeJSON, ctx: DocxSerializerContext): string {
    switch (node.type) {
        case "heading1":
            return `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>${serializeRunsToOoxml(node.runs, ctx)}</w:p>`;
        case "heading2":
            return `<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr>${serializeRunsToOoxml(node.runs, ctx)}</w:p>`;
        case "heading3":
            return `<w:p><w:pPr><w:pStyle w:val="Heading3"/></w:pPr>${serializeRunsToOoxml(node.runs, ctx)}</w:p>`;
        case "page-break":
            return `<w:p><w:r><w:br w:type="page"/></w:r></w:p>`;
        case "divider":
            return `<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="CBD5E1"/></w:pBdr></w:pPr></w:p>`;
        case "quote":
            return `<w:p><w:pPr><w:ind w:left="480"/><w:pBdr><w:left w:val="single" w:sz="18" w:space="8" w:color="2563EB"/></w:pBdr></w:pPr>${serializeRunsToOoxml(node.runs, ctx)}</w:p>`;
        case "code-block":
            return `<w:p><w:pPr><w:shd w:val="clear" w:color="auto" w:fill="F1F5F9"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/></w:rPr><w:t xml:space="preserve">${escapeXml(extractNodeText(node))}</w:t></w:r></w:p>`;
        case "task": {
            const prefix = node.attrs?.checked === true ? "☑ " : "☐ ";
            return `<w:p><w:r><w:t xml:space="preserve">${prefix}</w:t></w:r>${serializeRunsToOoxml(node.runs, ctx)}</w:p>`;
        }
        case "equation": {
            const latex = typeof node.attrs?.latex === "string" ? node.attrs.latex : "";
            return `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">${escapeXml(latex)}</w:t></w:r></w:p>`;
        }
        case "toc": {
            const title = typeof node.attrs?.title === "string" ? node.attrs.title : "목차";
            return `<w:p><w:pPr><w:pStyle w:val="Heading3"/></w:pPr><w:r><w:t>${escapeXml(title)}</w:t></w:r></w:p>`;
        }
        case "list": {
            return (node.children ?? [])
                .map((item, idx) => {
                    const numbered = item.attrs?.listType === "numbered";
                    const level = Math.max(0, Number(item.attrs?.level ?? 0) || 0);
                    const leftTwips = 360 + level * 360;
                    const marker = numbered ? `${idx + 1}. ` : "• ";
                    return `<w:p><w:pPr><w:ind w:left="${leftTwips}"/></w:pPr><w:r><w:t xml:space="preserve">${marker}</w:t></w:r>${serializeRunsToOoxml(item.runs, ctx)}</w:p>`;
                })
                .join("");
        }
        case "callout":
        case "toggle": {
            const headerXml = node.type === "toggle"
                ? `<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>${escapeXml(String(node.attrs?.title ?? "토글 섹션"))}</w:t></w:r></w:p>`
                : "";
            const bodyXml = (node.children ?? []).map(c => serializeBlockToOoxml(c, ctx)).join("");
            return headerXml + bodyXml;
        }
        case "columns":
        case "column": {
            return (node.children ?? []).map(c => serializeBlockToOoxml(c, ctx)).join("");
        }
        case "figure": {
            return (node.children ?? []).map(c => serializeBlockToOoxml(c, ctx)).join("");
        }
        case "image-block":
        case "image": {
            const inlineXml = serializeRunsToOoxml(node.runs, ctx);
            if (inlineXml) return `<w:p>${inlineXml}</w:p>`;
            const alt = typeof node.attrs?.alt === "string" && node.attrs.alt ? node.attrs.alt : "Image";
            const src = typeof node.attrs?.src === "string" && node.attrs.src ? ` (${node.attrs.src})` : "";
            return `<w:p><w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">[Image: ${escapeXml(alt + src)}]</w:t></w:r></w:p>`;
        }
        case "caption": {
            return `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">${escapeXml(extractNodeText(node))}</w:t></w:r></w:p>`;
        }
        case "embed": {
            const title = typeof node.attrs?.title === "string" && node.attrs.title ? node.attrs.title : "";
            const ref =
                (typeof node.attrs?.unitId === "string" && node.attrs.unitId) ||
                (typeof node.attrs?.targetUnitId === "string" && node.attrs.targetUnitId) ||
                (typeof node.attrs?.src === "string" && node.attrs.src) ||
                "embed";
            const label = title ? `[Embed: ${title} (${ref})]` : `[Embed: ${ref}]`;
            return `<w:p><w:r><w:rPr><w:b/><w:color w:val="2563EB"/></w:rPr><w:t xml:space="preserve">${escapeXml(label)}</w:t></w:r></w:p>`;
        }
        case "table": {
            const activeVMerge = new Map<number, {remaining: number; colspan: number; bg: string}>();
            const rowsXml = (node.children ?? [])
                .map(row => {
                    const cells = row.children ?? [];
                    const outCells: string[] = [];
                    let cIdx = 0;
                    while (cIdx < cells.length) {
                        const active = activeVMerge.get(cIdx);
                        if (active && active.remaining > 0) {
                            const tcPr: string[] = [];
                            if (active.colspan > 1) tcPr.push(`<w:gridSpan w:val="${active.colspan}"/>`);
                            tcPr.push("<w:vMerge/>");
                            if (active.bg) tcPr.push(`<w:shd w:val="clear" w:color="auto" w:fill="${active.bg}"/>`);
                            outCells.push(`<w:tc><w:tcPr>${tcPr.join("")}</w:tcPr><w:p/></w:tc>`);
                            active.remaining -= 1;
                            if (active.remaining <= 0) activeVMerge.delete(cIdx);
                            cIdx += active.colspan;
                            continue;
                        }
                        const cell = cells[cIdx];
                        if (cell.attrs?.spanned) {
                            cIdx += 1;
                            continue;
                        }
                        const cs = Math.max(1, Number(cell.attrs?.colspan ?? 1) || 1);
                        const rs = Math.max(1, Number(cell.attrs?.rowspan ?? 1) || 1);
                        const bg =
                            typeof cell.attrs?.backgroundColor === "string" && /^#[0-9a-fA-F]{6}$/.test(cell.attrs.backgroundColor)
                                ? cell.attrs.backgroundColor.slice(1).toUpperCase()
                                : "";
                        const tcPr: string[] = [];
                        if (cs > 1) tcPr.push(`<w:gridSpan w:val="${cs}"/>`);
                        if (rs > 1) {
                            tcPr.push('<w:vMerge w:val="restart"/>');
                            activeVMerge.set(cIdx, {remaining: rs - 1, colspan: cs, bg});
                        }
                        if (bg) tcPr.push(`<w:shd w:val="clear" w:color="auto" w:fill="${bg}"/>`);
                        const tcPrXml = tcPr.length > 0 ? `<w:tcPr>${tcPr.join("")}</w:tcPr>` : "";
                        const cellBlocks = cell.children?.[0]?.children ?? [];
                        const inner = cellBlocks.length > 0
                            ? cellBlocks.map(b => serializeBlockToOoxml(b, ctx)).join("")
                            : "<w:p/>";
                        outCells.push(`<w:tc>${tcPrXml}${inner}</w:tc>`);
                        cIdx += cs;
                    }
                    return `<w:tr>${outCells.join("")}</w:tr>`;
                })
                .join("");
            return `<w:tbl><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:color="CBD5E1"/><w:left w:val="single" w:sz="4" w:color="CBD5E1"/><w:bottom w:val="single" w:sz="4" w:color="CBD5E1"/><w:right w:val="single" w:sz="4" w:color="CBD5E1"/><w:insideH w:val="single" w:sz="4" w:color="CBD5E1"/><w:insideV w:val="single" w:sz="4" w:color="CBD5E1"/></w:tblBorders></w:tblPr>${rowsXml}</w:tbl>`;
        }
        default: {
            const style = (node.attrs?.style as {align?: string; indent?: number} | undefined) ?? {};
            const pPr: string[] = [];
            if (style.align && style.align !== "left") {
                const jc = style.align === "justify" ? "both" : style.align;
                pPr.push(`<w:jc w:val="${jc}"/>`);
            }
            if (typeof style.indent === "number" && style.indent > 0) {
                pPr.push(`<w:ind w:left="${Math.round(style.indent * 360)}"/>`);
            }
            const pPrXml = pPr.length > 0 ? `<w:pPr>${pPr.join("")}</w:pPr>` : "";
            return `<w:p>${pPrXml}${serializeRunsToOoxml(node.runs, ctx)}</w:p>`;
        }
    }
}

const CONTENT_TYPES_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>`;

const ROOT_RELS_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

function buildWordRelsXml(hyperlinks: ReadonlyArray<{id: string; url: string}>): string {
    const extraRels = hyperlinks
        .map(
            h =>
                `  <Relationship Id="${h.id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${escapeXml(h.url)}" TargetMode="External"/>`,
        )
        .join("\n");
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>${extraRels ? `\n${extraRels}` : ""}
</Relationships>`;
}

const STYLES_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:rPr><w:sz w:val="22"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:rPr><w:b/><w:sz w:val="44"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading2">
    <w:name w:val="heading 2"/>
    <w:rPr><w:b/><w:sz w:val="34"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading3">
    <w:name w:val="heading 3"/>
    <w:rPr><w:b/><w:sz w:val="28"/></w:rPr>
  </w:style>
</w:styles>`;

/**
 * Serializes a DocOffice CRDT document model into a valid OpenXML `.docx` binary (Uint8Array).
 */
export function documentToDocxBytes(model: NodeJSON): Uint8Array {
    const hyperlinks: Array<{id: string; url: string}> = [];
    const urlToRelId = new Map<string, string>();
    const ctx: DocxSerializerContext = {
        registerHyperlink(url: string): string {
            const existing = urlToRelId.get(url);
            if (existing) return existing;
            const id = `rId${hyperlinks.length + 2}`;
            urlToRelId.set(url, id);
            hyperlinks.push({id, url});
            return id;
        },
    };
    const bodyContent = (model.children ?? []).map(node => serializeBlockToOoxml(node, ctx)).join("");
    const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>${bodyContent}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body>
</w:document>`;

    return createZipStore([
        {name: "[Content_Types].xml", data: encodeUtf8(CONTENT_TYPES_XML)},
        {name: "_rels/.rels", data: encodeUtf8(ROOT_RELS_XML)},
        {name: "word/_rels/document.xml.rels", data: encodeUtf8(buildWordRelsXml(hyperlinks))},
        {name: "word/styles.xml", data: encodeUtf8(STYLES_XML)},
        {name: "word/document.xml", data: encodeUtf8(documentXml)},
    ]);
}

// ── OpenXML DOCX Parser ──────────────────────────────────────────────────

function parseSingleOoxmlRunList(xmlFragment: string, linkUrl?: string): Run[] {
    const runs: Run[] = [];
    const runRe = /<w:r\b[^>]*>([\s\S]*?)<\/w:r>/g;
    let m: RegExpExecArray | null;
    while ((m = runRe.exec(xmlFragment)) !== null) {
        const inner = m[1];
        const marks: Marks = {};
        if (linkUrl && /^https?:\/\/\S+$/.test(linkUrl)) {
            marks.link = linkUrl;
        }
        const rPrMatch = /<w:rPr\b[^>]*>([\s\S]*?)<\/w:rPr>/.exec(inner);
        if (rPrMatch) {
            const pr = rPrMatch[1];
            if (/<w:b(?:\s*\/|(?:\s+w:val="(?:1|true)"))/i.test(pr)) marks.bold = true;
            if (/<w:i(?:\s*\/|(?:\s+w:val="(?:1|true)"))/i.test(pr)) marks.italic = true;
            if (/<w:u\b/i.test(pr) && !/w:val="none"/i.test(pr)) marks.underline = true;
            if (/<w:strike(?:\s*\/|(?:\s+w:val="(?:1|true)"))/i.test(pr)) marks.strike = true;
            if (/w:val="superscript"/i.test(pr)) marks.superscript = true;
            if (/w:val="subscript"/i.test(pr)) marks.subscript = true;
            const colorM = /<w:color\b[^>]*w:val="([0-9A-Fa-f]{6})"/i.exec(pr);
            if (colorM) marks.color = `#${colorM[1].toLowerCase()}`;
            const szM = /<w:sz\b[^>]*w:val="(\d+)"/i.exec(pr);
            if (szM) {
                const px = Math.round(Number(szM[1]) / 2);
                if (px >= 8 && px <= 96 && px !== 15) marks.fontSize = px;
            }
        }
        const textRe = /<w:t\b[^>]*>([\s\S]*?)<\/w:t>/g;
        let tm: RegExpExecArray | null;
        let combined = "";
        while ((tm = textRe.exec(inner)) !== null) {
            combined += unescapeXml(tm[1]);
        }
        if (combined) {
            runs.push({text: combined, marks});
        }
    }
    return runs;
}

function parseOoxmlRuns(pXml: string, hyperlinkRels?: ReadonlyMap<string, string>): Run[] {
    if (!/<w:hyperlink\b/i.test(pXml)) {
        return parseSingleOoxmlRunList(pXml);
    }
    const runs: Run[] = [];
    const tokenRe = /<w:hyperlink\b([^>]*)>([\s\S]*?)<\/w:hyperlink>|<w:r\b[^>]*>[\s\S]*?<\/w:r>/gi;
    let m: RegExpExecArray | null;
    while ((m = tokenRe.exec(pXml)) !== null) {
        if (m[1] !== undefined && m[2] !== undefined) {
            const ridM = /\br:id="([^"]+)"/i.exec(m[1]);
            const url = ridM && hyperlinkRels ? hyperlinkRels.get(ridM[1]) : undefined;
            runs.push(...parseSingleOoxmlRunList(m[2], url));
        } else {
            runs.push(...parseSingleOoxmlRunList(m[0]));
        }
    }
    return runs;
}

function parseOoxmlParagraph(pXml: string, hyperlinkRels?: ReadonlyMap<string, string>): NodeJSON {
    if (/<w:br\b[^>]*w:type="page"/i.test(pXml)) {
        return {type: "page-break"};
    }
    const styleM = /<w:pStyle\b[^>]*w:val="([^"]+)"/i.exec(pXml);
    const styleVal = (styleM?.[1] ?? "").toLowerCase();
    const runs = parseOoxmlRuns(pXml, hyperlinkRels);

    if (styleVal === "heading1" || styleVal === "title" || styleVal === "1") {
        return {type: "heading1", runs};
    }
    if (styleVal === "heading2" || styleVal === "subtitle" || styleVal === "2") {
        return {type: "heading2", runs};
    }
    if (styleVal === "heading3" || styleVal === "3") {
        return {type: "heading3", runs};
    }

    const jcM = /<w:jc\b[^>]*w:val="([^"]+)"/i.exec(pXml);
    const jc = jcM?.[1]?.toLowerCase();
    const align = jc === "center" ? "center" : jc === "right" ? "right" : jc === "both" ? "justify" : "left";
    return align !== "left"
        ? {type: "paragraph", attrs: {style: {align}}, runs}
        : {type: "paragraph", runs};
}

function parseOoxmlCellParagraphs(cXml: string, hyperlinkRels?: ReadonlyMap<string, string>): NodeJSON[] {
    const tcPrRemoved = cXml.replace(/<w:tcPr\b[^>]*>[\s\S]*?<\/w:tcPr>/gi, "");
    const paragraphs: NodeJSON[] = [];
    const pRe = /<w:p(?:\s[^>]*|\/)?>([\s\S]*?<\/w:p>)?/gi;
    let pm: RegExpExecArray | null;
    while ((pm = pRe.exec(tcPrRemoved)) !== null) {
        const fullTag = pm[0];
        if (fullTag.startsWith("<w:pPr") || fullTag.startsWith("<w:pBdr") || fullTag.startsWith("<w:pStyle")) {
            continue;
        }
        if (fullTag.endsWith("/>")) {
            paragraphs.push({type: "paragraph", runs: []});
        } else {
            paragraphs.push({type: "paragraph", runs: parseOoxmlRuns(fullTag, hyperlinkRels)});
        }
    }
    if (paragraphs.length === 0) {
        return [{type: "paragraph", runs: parseOoxmlRuns(tcPrRemoved, hyperlinkRels)}];
    }
    return paragraphs;
}

function parseOoxmlTable(tblXml: string, hyperlinkRels?: ReadonlyMap<string, string>): NodeJSON | null {
    interface ParsedRawCell {
        paragraphs: NodeJSON[];
        colspan: number;
        bg: string;
        vMerge: "none" | "restart" | "continue";
    }
    const rowRe = /<w:tr\b[^>]*>([\s\S]*?)<\/w:tr>/g;
    const rawRows: ParsedRawCell[][] = [];
    let rm: RegExpExecArray | null;
    while ((rm = rowRe.exec(tblXml)) !== null) {
        const cells: ParsedRawCell[] = [];
        const cellRe = /<w:tc\b[^>]*>([\s\S]*?)<\/w:tc>/g;
        let cm: RegExpExecArray | null;
        while ((cm = cellRe.exec(rm[1])) !== null) {
            const cXml = cm[1];
            const tcPrM = /<w:tcPr\b[^>]*>([\s\S]*?)<\/w:tcPr>/i.exec(cXml);
            const tcPr = tcPrM ? tcPrM[1] : "";
            const spanM = /<w:gridSpan\b[^>]*w:val="(\d+)"/i.exec(tcPr);
            const colspan = Math.max(1, Number(spanM?.[1] ?? "1") || 1);
            const shdM = /<w:shd\b[^>]*w:fill="([0-9A-Fa-f]{6})"/i.exec(tcPr);
            const bg = shdM ? `#${shdM[1].toLowerCase()}` : "";
            let vMerge: "none" | "restart" | "continue" = "none";
            const vmM = /<w:vMerge\b([^>]*)\/?>/i.exec(tcPr);
            if (vmM) {
                const valM = /w:val="([^"]+)"/i.exec(vmM[1]);
                vMerge = valM && valM[1].toLowerCase() === "restart" ? "restart" : "continue";
            }
            const paragraphs = parseOoxmlCellParagraphs(cXml, hyperlinkRels);
            cells.push({paragraphs, colspan, bg, vMerge});
        }
        if (cells.length > 0) rawRows.push(cells);
    }
    if (rawRows.length === 0) return null;

    const maxCols = Math.max(...rawRows.map(r => r.reduce((sum, c) => sum + c.colspan, 0)));
    const grid: NodeJSON[][] = [];
    const activeAnchors = new Map<number, {rowIdx: number; colspan: number}>();

    const makeEmptySlave = (): NodeJSON => ({
        type: "cell",
        attrs: {spanned: true},
        children: [{type: "cell-body", children: [{type: "paragraph", runs: []}]}],
    });

    rawRows.forEach((row, rIdx) => {
        const cellNodes: NodeJSON[] = [];
        let colCursor = 0;
        for (const c of row) {
            if (c.vMerge === "continue") {
                const anchor = activeAnchors.get(colCursor);
                if (anchor) {
                    const anchorCell = grid[anchor.rowIdx]?.[colCursor];
                    if (anchorCell) {
                        const prevRs = Math.max(1, Number(anchorCell.attrs?.rowspan ?? 1) || 1);
                        anchorCell.attrs = {...(anchorCell.attrs ?? {}), rowspan: prevRs + 1};
                    }
                    for (let k = 0; k < c.colspan; k++) {
                        cellNodes.push(makeEmptySlave());
                    }
                    colCursor += c.colspan;
                    continue;
                }
            } else {
                for (let k = 0; k < c.colspan; k++) {
                    activeAnchors.delete(colCursor + k);
                }
                if (c.vMerge === "restart") {
                    activeAnchors.set(colCursor, {rowIdx: rIdx, colspan: c.colspan});
                }
            }

            cellNodes.push({
                type: "cell",
                attrs: {
                    ...(c.colspan > 1 ? {colspan: c.colspan} : {}),
                    ...(c.bg ? {backgroundColor: c.bg} : {}),
                },
                children: [{type: "cell-body", children: c.paragraphs}],
            });
            for (let k = 1; k < c.colspan; k++) {
                cellNodes.push(makeEmptySlave());
            }
            colCursor += c.colspan;
        }
        while (cellNodes.length < maxCols) {
            cellNodes.push({
                type: "cell",
                children: [{type: "cell-body", children: [{type: "paragraph", runs: []}]}],
            });
        }
        grid.push(cellNodes);
    });

    const rows: NodeJSON[] = grid.map(cellNodes => ({type: "row", children: cellNodes}));
    return {type: "table", attrs: {header: true}, children: rows};
}

/**
 * Parses an OpenXML `.docx` binary (Uint8Array) into valid OFFICE_DOC_SCHEMA CRDT nodes.
 */
export async function docxBytesToDocumentNodes(bytes: Uint8Array): Promise<NodeJSON[]> {
    const docXmlBytes = await readZipEntry(bytes, "word/document.xml");
    if (!docXmlBytes) {
        throw new Error("Invalid .docx archive: missing word/document.xml");
    }
    const relsBytes = await readZipEntry(bytes, "word/_rels/document.xml.rels");
    const hyperlinkRels = new Map<string, string>();
    if (relsBytes) {
        const relsXml = decodeUtf8(relsBytes);
        for (const rm of relsXml.matchAll(/<Relationship\b([^>]*)\/?>/gi)) {
            const attrs = rm[1];
            const idM = /\bId="([^"]+)"/i.exec(attrs);
            const targetM = /\bTarget="([^"]+)"/i.exec(attrs);
            const typeM = /\bType="([^"]+)"/i.exec(attrs);
            if (idM && targetM) {
                const target = unescapeXml(targetM[1]).trim();
                const isHyperlink = (typeM && /\/hyperlink$/i.test(typeM[1])) || /^https?:\/\//i.test(target);
                if (isHyperlink && /^https?:\/\/\S+$/.test(target)) {
                    hyperlinkRels.set(idM[1], target);
                }
            }
        }
    }

    const xml = decodeUtf8(docXmlBytes);
    const bodyM = /<w:body\b[^>]*>([\s\S]*?)<\/w:body>/i.exec(xml);
    const body = bodyM ? bodyM[1] : xml;

    const nodes: NodeJSON[] = [];
    // Walk top-level <w:p> and <w:tbl> elements in document order
    let pos = 0;
    while (pos < body.length) {
        const nextP = body.indexOf("<w:p", pos);
        const nextTbl = body.indexOf("<w:tbl", pos);
        if (nextP < 0 && nextTbl < 0) break;

        const isTbl = nextTbl >= 0 && (nextP < 0 || nextTbl < nextP);
        if (isTbl) {
            const endTbl = body.indexOf("</w:tbl>", nextTbl);
            if (endTbl < 0) break;
            const tblXml = body.slice(nextTbl, endTbl + 8);
            const tblNode = parseOoxmlTable(tblXml, hyperlinkRels);
            if (tblNode) nodes.push(tblNode);
            pos = endTbl + 8;
        } else {
            // Check self-closing <w:p/> vs <w:p ...>...</w:p>
            const tagClose = body.indexOf(">", nextP);
            if (tagClose < 0) break;
            const nextChar = body[nextP + 4];
            if (nextChar !== " " && nextChar !== ">" && nextChar !== "/") {
                // Skip <w:pPr>, <w:pBdr>, <w:pgSz>, etc.
                pos = nextP + 4;
                continue;
            }
            if (body[tagClose - 1] === "/") {
                nodes.push({type: "paragraph", runs: []});
                pos = tagClose + 1;
            } else {
                const endP = body.indexOf("</w:p>", tagClose);
                if (endP < 0) break;
                const pXml = body.slice(nextP, endP + 6);
                nodes.push(parseOoxmlParagraph(pXml, hyperlinkRels));
                pos = endP + 6;
            }
        }
    }

    return nodes.length > 0 ? nodes : [{type: "paragraph", runs: []}];
}
