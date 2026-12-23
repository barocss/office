import type {NodeJSON} from "@barocss/doc-sync";
import {createShapeNode, createSlideNode, createTextBoxNode} from "./model.js";
import type {SlideChartDatum, SlideChartKind, SlideObjectView, SlideShapeKind, SlideView} from "./model.js";

const PPTX_CHART_META_PREFIX = "barocss-chart:";

interface SerializedPptxChartMeta {
    kind?: SlideChartKind;
    title?: string;
    data?: SlideChartDatum[];
    accentColor?: string;
    sourceUnitId?: string;
    sourceRange?: string;
}

const CRC32_TABLE = (() => {
    const table = new Uint32Array(256);
    for (let i = 0; i < 256; i++) {
        let c = i;
        for (let k = 0; k < 8; k++) c = (c & 1) !== 0 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
        table[i] = c >>> 0;
    }
    return table;
})();

function crc32(bytes: Uint8Array): number {
    let crc = 0xffffffff;
    for (let i = 0; i < bytes.length; i++) crc = CRC32_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
    return (crc ^ 0xffffffff) >>> 0;
}

function encodeUtf8(text: string): Uint8Array {
    return new TextEncoder().encode(text);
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

function escapeXml(text: string): string {
    return text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

// 1280×720px -> 12192000×6858000 EMU (standard 16:9 PowerPoint widescreen)
const PX_TO_EMU = 9525;

function hexClean(color: string | undefined, fallback: string): string {
    if (color && /^#[0-9a-fA-F]{6}$/.test(color)) return color.slice(1).toUpperCase();
    return fallback;
}

function shapePresetGeom(kind: SlideObjectView["shapeKind"]): string {
    if (kind === "ellipse") return "ellipse";
    if (kind === "diamond") return "diamond";
    if (kind === "triangle") return "triangle";
    if (kind === "arrow") return "rightArrow";
    if (kind === "line") return "line";
    return "roundRect";
}

function serializeSlideObjectXml(obj: SlideObjectView, shapeId: number): string {
    if (obj.hidden || (obj.type as string) === "object-group") return "";
    const x = Math.round(obj.frame.x * PX_TO_EMU);
    const y = Math.round(obj.frame.y * PX_TO_EMU);
    const cx = Math.max(9525, Math.round(obj.frame.width * PX_TO_EMU));
    const cy = Math.max(9525, Math.round(obj.frame.height * PX_TO_EMU));
    const rot = Math.round((obj.frame.rotation ?? 0) * 60000);
    const xfrm = `<a:xfrm${rot ? ` rot="${rot}"` : ""}><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>`;

    if (obj.type === "shape") {
        const fill = hexClean(obj.fill, "EFF6FF");
        const stroke = hexClean(obj.stroke, "2563EB");
        const strokeW = Math.round((obj.strokeWidth ?? 2) * 12700);
        const lines = (obj.label ?? "").split("\n").filter(Boolean);
        const paras = lines.length > 0
            ? lines.map(l => `<a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="ko-KR" sz="1800" b="1"/><a:t>${escapeXml(l)}</a:t></a:r></a:p>`).join("")
            : "<a:p/>";
        return `<p:sp>
  <p:nvSpPr><p:cNvPr id="${shapeId}" name="Shape ${shapeId}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
  <p:spPr>${xfrm}<a:prstGeom prst="${shapePresetGeom(obj.shapeKind)}"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="${fill}"/></a:solidFill><a:ln w="${strokeW}"><a:solidFill><a:srgbClr val="${stroke}"/></a:solidFill></a:ln></p:spPr>
  <p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/>${paras}</p:txBody>
</p:sp>`;
    }

    if (obj.type === "table" && obj.tableRows && obj.tableRows.length > 0) {
        const rows = obj.tableRows;
        const colCount = Math.max(1, ...rows.map(r => r.length));
        const colW = Math.max(95250, Math.round(cx / colCount));
        const rowH = Math.max(95250, Math.round(cy / rows.length));
        const headerFill = hexClean(obj.headerFill, "EFF6FF");
        const gridCols = Array.from({length: colCount}, () => `<a:gridCol w="${colW}"/>`).join("");
        const trXml = rows
            .map((row, rIdx) => {
                const cells = Array.from({length: colCount}, (_, cIdx) => {
                    const txt = escapeXml(row[cIdx] ?? "");
                    const fillXml = rIdx === 0 ? `<a:solidFill><a:srgbClr val="${headerFill}"/></a:solidFill>` : `<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>`;
                    const bAttr = rIdx === 0 ? ' b="1"' : "";
                    return `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="ko-KR" sz="1400"${bAttr}/><a:t>${txt}</a:t></a:r></a:p></a:txBody><a:tcPr>${fillXml}</a:tcPr></a:tc>`;
                }).join("");
                return `<a:tr h="${rowH}">${cells}</a:tr>`;
            })
            .join("");
        return `<p:graphicFrame>
  <p:nvGraphicFramePr><p:cNvPr id="${shapeId}" name="Table ${shapeId}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>
  <p:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></p:xfrm>
  <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1" bandRow="1"/><a:tblGrid>${gridCols}</a:tblGrid>${trXml}</a:tbl></a:graphicData></a:graphic>
</p:graphicFrame>`;
    }

    if (obj.type === "chart") {
        const title = obj.chartTitle || "Chart";
        const chartMeta: SerializedPptxChartMeta = {
            kind: obj.chartKind ?? "bar",
            title,
            data: obj.chartData ?? [],
            accentColor: obj.accentColor ?? "#2563eb",
            sourceUnitId: obj.chartSourceUnitId ?? "",
            sourceRange: obj.chartSourceRange ?? "",
        };
        const chartDescr = `${PPTX_CHART_META_PREFIX}${JSON.stringify(chartMeta)}`;
        const dataLines = (obj.chartData ?? []).map(d => `${d.label}: ${d.value}`);
        const paras = [title, ...dataLines]
            .map((line, idx) => `<a:p><a:r><a:rPr lang="ko-KR" sz="${idx === 0 ? 1800 : 1400}"${idx === 0 ? ' b="1"' : ""}/><a:t>${escapeXml(line)}</a:t></a:r></a:p>`)
            .join("");
        return `<p:sp>
  <p:nvSpPr><p:cNvPr id="${shapeId}" name="Chart ${shapeId}" descr="${escapeXml(chartDescr)}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
  <p:spPr>${xfrm}<a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="F8FAFC"/></a:solidFill><a:ln w="19050"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:ln></p:spPr>
  <p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>${paras}</p:txBody>
</p:sp>`;
    }

    const rawText = obj.type === "image" ? `[Image: ${obj.alt || "Image"}]` : (obj.text ?? "");
    const fontSizePt = Math.round((obj.fontSize ?? (obj.frame.y < 180 && obj.frame.width > 500 ? 32 : 18)) * 100);
    const algn = obj.textAlign === "center" ? "ctr" : obj.textAlign === "right" ? "r" : "l";
    const textColor = hexClean(obj.textColor, "0F172A");
    const paras = rawText
        .split("\n")
        .map(line => `<a:p><a:pPr algn="${algn}"/><a:r><a:rPr lang="ko-KR" sz="${fontSizePt}"><a:solidFill><a:srgbClr val="${textColor}"/></a:solidFill></a:rPr><a:t>${escapeXml(line)}</a:t></a:r></a:p>`)
        .join("");
    return `<p:sp>
  <p:nvSpPr><p:cNvPr id="${shapeId}" name="TextBox ${shapeId}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
  <p:spPr>${xfrm}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
  <p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>${paras || "<a:p/>"}</p:txBody>
</p:sp>`;
}

/**
 * Serializes a DocOffice Slide Deck into a valid 16:9 OpenXML `.pptx` PowerPoint archive (Uint8Array).
 */
export function slidesToPptxBytes(deck: readonly SlideView[]): Uint8Array {
    const slides = deck.length > 0 ? deck : [];
    const slideOverrides = slides
        .map((s, i) => {
            const base = `  <Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`;
            return s.notes && s.notes.trim()
                ? `${base}\n  <Override PartName="/ppt/notesSlides/notesSlide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>`
                : base;
        })
        .join("\n");

    const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
${slideOverrides}
</Types>`;

    const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>`;

    const presRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
${slides.map((_, i) => `  <Relationship Id="rId${i + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${i + 1}.xml"/>`).join("\n")}
</Relationships>`;

    const sldIdLst = slides
        .map((_, i) => `    <p:sldId id="${256 + i}" r:id="rId${i + 2}"/>`)
        .join("\n");

    const presentationXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst>
${sldIdLst}
  </p:sldIdLst>
  <p:sldSz cx="12192000" cy="6858000"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>`;

    const slideMasterXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
</p:sldMaster>`;

    const slideMasterRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>`;

    const slideLayoutXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank">
  <p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>
</p:sldLayout>`;

    const slideRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>`;

    const entries: Array<{name: string; data: Uint8Array}> = [
        {name: "[Content_Types].xml", data: encodeUtf8(contentTypes)},
        {name: "_rels/.rels", data: encodeUtf8(rootRels)},
        {name: "ppt/presentation.xml", data: encodeUtf8(presentationXml)},
        {name: "ppt/_rels/presentation.xml.rels", data: encodeUtf8(presRels)},
        {name: "ppt/slideMasters/slideMaster1.xml", data: encodeUtf8(slideMasterXml)},
        {name: "ppt/slideMasters/_rels/slideMaster1.xml.rels", data: encodeUtf8(slideMasterRels)},
        {name: "ppt/slideLayouts/slideLayout1.xml", data: encodeUtf8(slideLayoutXml)},
    ];

    slides.forEach((slide, idx) => {
        const bgHex = hexClean(slide.canvas.background, "FFFFFF");
        const shapesXml = slide.objects.map((o, j) => serializeSlideObjectXml(o, j + 2)).join("\n");
        const slideXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgPr><a:solidFill><a:srgbClr val="${bgHex}"/></a:solidFill></p:bgPr></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
      ${shapesXml}
    </p:spTree>
  </p:cSld>
</p:sld>`;
        const hasNotes = Boolean(slide.notes && slide.notes.trim());
        const perSlideRelsXml = hasNotes
            ? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide${idx + 1}.xml"/>
</Relationships>`
            : slideRelsXml;
        entries.push({name: `ppt/slides/slide${idx + 1}.xml`, data: encodeUtf8(slideXml)});
        entries.push({name: `ppt/slides/_rels/slide${idx + 1}.xml.rels`, data: encodeUtf8(perSlideRelsXml)});
        if (hasNotes) {
            const notesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:spTree><p:sp><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${escapeXml(slide.notes)}</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld>
</p:notes>`;
            entries.push({name: `ppt/notesSlides/notesSlide${idx + 1}.xml`, data: encodeUtf8(notesXml)});
        }
    });

    return createZipStore(entries);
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
        let pos = 0;
        for (const c of chunks) {
            out.set(c, pos);
            pos += c.length;
        }
        return out;
    }
    throw new Error("DecompressionStream('deflate-raw') is not available in this runtime");
}

async function readAllZipEntries(zip: Uint8Array): Promise<Map<string, Uint8Array>> {
    const map = new Map<string, Uint8Array>();
    const view = new DataView(zip.buffer, zip.byteOffset, zip.byteLength);
    let eocdOffset = -1;
    for (let i = zip.byteLength - 22; i >= Math.max(0, zip.byteLength - 65557); i--) {
        if (view.getUint32(i, true) === 0x06054b50) {
            eocdOffset = i;
            break;
        }
    }
    if (eocdOffset < 0) return map;

    const totalEntries = view.getUint16(eocdOffset + 10, true);
    let ptr = view.getUint32(eocdOffset + 16, true);
    const decoder = new TextDecoder("utf-8");

    for (let i = 0; i < totalEntries && ptr + 46 <= zip.byteLength; i++) {
        if (view.getUint32(ptr, true) !== 0x02014b50) break;
        const method = view.getUint16(ptr + 10, true);
        const compSize = view.getUint32(ptr + 20, true);
        const nameLen = view.getUint16(ptr + 28, true);
        const extraLen = view.getUint16(ptr + 30, true);
        const commentLen = view.getUint16(ptr + 32, true);
        const localOffset = view.getUint32(ptr + 42, true);
        const name = decoder.decode(zip.subarray(ptr + 46, ptr + 46 + nameLen));
        ptr += 46 + nameLen + extraLen + commentLen;

        if (localOffset + 30 > zip.byteLength || view.getUint32(localOffset, true) !== 0x04034b50) continue;
        const lNameLen = view.getUint16(localOffset + 26, true);
        const lExtraLen = view.getUint16(localOffset + 28, true);
        const dataStart = localOffset + 30 + lNameLen + lExtraLen;
        const raw = zip.subarray(dataStart, dataStart + compSize);
        if (method === 0) {
            map.set(name, raw);
        } else if (method === 8) {
            try {
                map.set(name, await inflateRawBytes(raw));
            } catch {
                // Skip unreadable entry
            }
        }
    }
    return map;
}

function unescapeXml(text: string): string {
    return text
        .replace(/&lt;/g, "<")
        .replace(/&gt;/g, ">")
        .replace(/&quot;/g, '"')
        .replace(/&apos;/g, "'")
        .replace(/&amp;/g, "&");
}

function extractXmlParagraphs(xml: string): string {
    const paras: string[] = [];
    for (const pm of xml.matchAll(/<a:p\b[^>]*>([\s\S]*?)<\/a:p>/g)) {
        const runs: string[] = [];
        for (const tm of pm[1].matchAll(/<a:t[^>]*>([\s\S]*?)<\/a:t>/g)) {
            runs.push(unescapeXml(tm[1]));
        }
        if (runs.length > 0) paras.push(runs.join(""));
    }
    return paras.join("\n").trim();
}

function parseXfrmPx(xml: string): {x: number; y: number; width: number; height: number; rotation: number} {
    const offM = /<a:off\b[^>]*\bx="(-?\d+)"[^>]*\by="(-?\d+)"/.exec(xml);
    const extM = /<a:ext\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"/.exec(xml);
    const rotM = /<a:xfrm\b[^>]*\brot="(-?\d+)"/.exec(xml);
    const x = offM ? Math.round(Number(offM[1]) / PX_TO_EMU) : 80;
    const y = offM ? Math.round(Number(offM[2]) / PX_TO_EMU) : 80;
    const width = extM ? Math.max(40, Math.round(Number(extM[1]) / PX_TO_EMU)) : 320;
    const height = extM ? Math.max(28, Math.round(Number(extM[2]) / PX_TO_EMU)) : 120;
    const rotation = rotM ? Math.round(Number(rotM[1]) / 60000) : 0;
    return {x, y, width, height, rotation};
}

function presetToShapeKind(prst: string): SlideShapeKind {
    if (prst === "ellipse" || prst === "oval") return "ellipse";
    if (prst === "diamond") return "diamond";
    if (prst === "triangle" || prst === "rtTriangle") return "triangle";
    if (prst.toLowerCase().includes("arrow")) return "arrow";
    if (prst === "line") return "line";
    return "rectangle";
}

function tryParseChartShape(
    block: string,
    text: string,
    frame: {x: number; y: number; width: number; height: number; rotation: number},
    z: number,
): NodeJSON | null {
    const descrMatch = /<p:cNvPr\b[^>]*\bdescr="([^"]*)"/.exec(block);
    if (descrMatch) {
        const descr = unescapeXml(descrMatch[1]);
        if (descr.startsWith(PPTX_CHART_META_PREFIX)) {
            try {
                const parsed = JSON.parse(descr.slice(PPTX_CHART_META_PREFIX.length)) as SerializedPptxChartMeta;
                const kind: SlideChartKind =
                    parsed.kind === "line" || parsed.kind === "pie" ? parsed.kind : "bar";
                const accentColor =
                    typeof parsed.accentColor === "string" && /^#[0-9a-fA-F]{6}$/.test(parsed.accentColor)
                        ? parsed.accentColor
                        : "#2563eb";
                const data = Array.isArray(parsed.data)
                    ? parsed.data
                          .filter(d => d && typeof d.label === "string" && Number.isFinite(Number(d.value)))
                          .map(d => ({label: d.label, value: Number(d.value)}))
                    : [];
                return {
                    type: "chart",
                    attrs: {
                        kind,
                        title: typeof parsed.title === "string" && parsed.title ? parsed.title : "Chart",
                        dataJson: JSON.stringify(data),
                        accentColor,
                        sourceUnitId: typeof parsed.sourceUnitId === "string" ? parsed.sourceUnitId : "",
                        sourceRange: typeof parsed.sourceRange === "string" ? parsed.sourceRange : "",
                        lastSyncedAt: "",
                        frame: {...frame, z},
                        shadow: true,
                    },
                };
            } catch {
                // Fall through to name="Chart ..." heuristic
            }
        }
    }
    if (/<p:cNvPr\b[^>]*\bname="Chart\s+\d+"/i.test(block) && text) {
        const lines = text.split("\n").map(l => l.trim()).filter(Boolean);
        if (lines.length >= 2) {
            const chartTitle = lines[0];
            const data: SlideChartDatum[] = [];
            for (let i = 1; i < lines.length; i++) {
                const m = /^(.+?):\s*(-?\d+(?:\.\d+)?)$/.exec(lines[i]);
                if (m) data.push({label: m[1].trim(), value: Number(m[2])});
            }
            if (data.length > 0) {
                return {
                    type: "chart",
                    attrs: {
                        kind: "bar",
                        title: chartTitle,
                        dataJson: JSON.stringify(data),
                        accentColor: "#2563eb",
                        sourceUnitId: "",
                        sourceRange: "",
                        lastSyncedAt: "",
                        frame: {...frame, z},
                        shadow: true,
                    },
                };
            }
        }
    }
    return null;
}

/**
 * Parses a standard OpenXML `.pptx` PowerPoint archive (stored or deflate-raw compressed)
 * into editable CRDT `slide` NodeJSON objects (backgrounds, text boxes, shapes, native tables, native charts, speaker notes).
 */
export async function pptxBytesToSlideNodes(bytes: Uint8Array): Promise<NodeJSON[]> {
    const entries = await readAllZipEntries(bytes);
    const decoder = new TextDecoder("utf-8");

    const slideEntries: Array<{num: number; xml: string}> = [];
    const notesByNum = new Map<number, string>();

    for (const [path, data] of entries.entries()) {
        const sm = /^ppt\/slides\/slide(\d+)\.xml$/i.exec(path);
        if (sm) {
            slideEntries.push({num: Number(sm[1]), xml: decoder.decode(data)});
            continue;
        }
        const nm = /^ppt\/notesSlides\/notesSlide(\d+)\.xml$/i.exec(path);
        if (nm) {
            notesByNum.set(Number(nm[1]), extractXmlParagraphs(decoder.decode(data)));
        }
    }

    slideEntries.sort((a, b) => a.num - b.num);
    const result: NodeJSON[] = [];

    for (const {num, xml} of slideEntries) {
        const bgMatch = /<p:bg\b[\s\S]*?<a:srgbClr\s+val="([0-9A-Fa-f]{6})"/.exec(xml);
        const background = bgMatch ? `#${bgMatch[1].toLowerCase()}` : "#ffffff";
        const objects: NodeJSON[] = [];
        let title = "";
        let zCounter = 5;

        // 1. Parse native PowerPoint tables (<p:graphicFrame> containing <a:tbl>)
        for (const gf of xml.matchAll(/<p:graphicFrame\b[\s\S]*?<\/p:graphicFrame>/g)) {
            const block = gf[0];
            if (!block.includes("<a:tbl")) continue;
            const frame = parseXfrmPx(block);
            const rows: string[][] = [];
            let headerFill = "#eff6ff";
            for (const tr of block.matchAll(/<a:tr\b[^>]*>([\s\S]*?)<\/a:tr>/g)) {
                const row: string[] = [];
                for (const tc of tr[1].matchAll(/<a:tc\b([^>]*)>([\s\S]*?)<\/a:tc>/g)) {
                    const tcAttrs = tc[1] ?? "";
                    const tcBody = tc[2] ?? "";
                    if (rows.length === 0 && row.length === 0) {
                        const hf = /<a:tcPr[\s\S]*?<a:srgbClr\s+val="([0-9A-Fa-f]{6})"/.exec(tcBody);
                        if (hf) headerFill = `#${hf[1].toLowerCase()}`;
                    }
                    const isMergedContinuation = /\bhMerge="(?:1|true)"/i.test(tcAttrs) || /\bvMerge="(?:1|true)"/i.test(tcAttrs);
                    row.push(isMergedContinuation ? "" : extractXmlParagraphs(tcBody));
                }
                if (row.length > 0) rows.push(row);
            }
            if (rows.length > 0) {
                objects.push({
                    type: "table",
                    attrs: {
                        rowsJson: JSON.stringify(rows),
                        headerFill,
                        accentColor: "#1d4ed8",
                        frame: {...frame, z: zCounter++},
                    },
                });
            }
        }

        // 2. Parse charts, shapes, and text boxes (<p:sp>)
        for (const sp of xml.matchAll(/<p:sp\b[\s\S]*?<\/p:sp>/g)) {
            const block = sp[0];
            const frame = parseXfrmPx(block);
            const text = extractXmlParagraphs(block);
            const chartNode = tryParseChartShape(block, text, frame, zCounter);
            if (chartNode) {
                zCounter += 1;
                objects.push(chartNode);
                continue;
            }
            const isTxBox = /txBox="1"/.test(block) || /<a:noFill\s*\/>/.test(block) || /name="TextBox/i.test(block);
            const spPrMatch = /<p:spPr\b[^>]*>([\s\S]*?)<\/p:spPr>/.exec(block);
            const spPr = spPrMatch?.[1] ?? "";
            const prstMatch = /<a:prstGeom\s+prst="([^"]+)"/.exec(spPr);
            const fillMatch = /<a:solidFill>\s*<a:srgbClr\s+val="([0-9A-Fa-f]{6})"/.exec(spPr);
            const lnMatch = /<a:ln\b[\s\S]*?<a:srgbClr\s+val="([0-9A-Fa-f]{6})"/.exec(spPr);

            if (isTxBox || (!fillMatch && !lnMatch && text)) {
                if (!title && text) title = text.split("\n")[0].slice(0, 64);
                const szMatch = /<a:rPr\b[^>]*\bsz="(\d+)"/.exec(block);
                const fontSize = szMatch ? Math.max(10, Math.min(120, Math.round(Number(szMatch[1]) / 100))) : 20;
                const tcMatch = /<a:rPr\b[\s\S]*?<a:srgbClr\s+val="([0-9A-Fa-f]{6})"/.exec(block);
                const algnMatch = /<a:pPr\b[^>]*\balgn="(l|ctr|r)"/.exec(block);
                const tb = createTextBoxNode({
                    text: text || "텍스트",
                    frame: {...frame, z: zCounter++},
                    bold: fontSize >= 24,
                });
                tb.attrs = {
                    ...(tb.attrs ?? {}),
                    fontSize,
                    textAlign: algnMatch?.[1] === "ctr" ? "center" : algnMatch?.[1] === "r" ? "right" : "left",
                    ...(tcMatch ? {textColor: `#${tcMatch[1].toLowerCase()}`} : {}),
                };
                objects.push(tb);
            } else {
                const kind = presetToShapeKind(prstMatch?.[1] ?? "roundRect");
                objects.push(
                    createShapeNode({
                        kind,
                        label: text,
                        fill: fillMatch ? `#${fillMatch[1].toLowerCase()}` : "#eff6ff",
                        stroke: lnMatch ? `#${lnMatch[1].toLowerCase()}` : "#2563eb",
                        frame: {...frame, z: zCounter++},
                    }),
                );
            }
        }

        result.push(
            createSlideNode({
                title: title || `슬라이드 ${num}`,
                background,
                notes: notesByNum.get(num) ?? "",
                objects,
            }),
        );
    }

    return result;
}
