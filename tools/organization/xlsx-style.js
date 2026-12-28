const ZIP_END_SIGNATURE = 0x06054b50;
const ZIP_CENTRAL_SIGNATURE = 0x02014b50;
const ZIP_LOCAL_SIGNATURE = 0x04034b50;
const utf8Decoder = new TextDecoder("utf-8");
const utf8Encoder = new TextEncoder();

const STYLES_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="0"/>
<fonts count="2">
<font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>
<font><b/><sz val="11"/><color rgb="00FFFFFF"/><name val="Calibri"/><family val="2"/></font>
</fonts>
<fills count="9">
<fill><patternFill patternType="none"/></fill>
<fill><patternFill patternType="gray125"/></fill>
<fill><patternFill patternType="solid"><fgColor rgb="0017365D"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="00FBE8E8"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="00FFFFFF"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="00F1F6FA"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="00FFF0CC"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="00E6F3FF"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="00E1F2E6"/><bgColor indexed="64"/></patternFill></fill>
</fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="9">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="3" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="4" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="5" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="6" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="7" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="8" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
<dxfs count="3">
<dxf><fill><patternFill><bgColor rgb="FFE1F2E6"/></patternFill></fill></dxf>
<dxf><fill><patternFill><bgColor rgb="FFFBE8E8"/></patternFill></fill></dxf>
<dxf><fill><patternFill><bgColor rgb="FFFFF0CC"/></patternFill></fill></dxf>
</dxfs>
<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>
</styleSheet>`;

function read16(view, offset) {
    return view.getUint16(offset, true);
}

function read32(view, offset) {
    return view.getUint32(offset, true);
}

function write16(view, offset, value) {
    view.setUint16(offset, value, true);
}

function write32(view, offset, value) {
    view.setUint32(offset, value, true);
}

function findEndRecord(bytes, view) {
    const earliest = Math.max(0, bytes.length - 22 - 0xffff);
    for (let offset = bytes.length - 22; offset >= earliest; offset -= 1) {
        if (read32(view, offset) === ZIP_END_SIGNATURE) return offset;
    }
    throw new Error("無法建立格式化活頁簿：找不到 ZIP 結尾目錄。");
}

function readZipEntries(bytes) {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const endOffset = findEndRecord(bytes, view);
    const entryCount = read16(view, endOffset + 10);
    const centralSize = read32(view, endOffset + 12);
    const centralOffset = read32(view, endOffset + 16);
    if (entryCount === 0xffff || centralOffset === 0xffffffff || centralSize === 0xffffffff) {
        throw new Error("無法建立格式化活頁簿：不支援 ZIP64 活頁簿。");
    }

    const entries = [];
    let offset = centralOffset;
    for (let index = 0; index < entryCount; index += 1) {
        if (read32(view, offset) !== ZIP_CENTRAL_SIGNATURE) {
            throw new Error("無法建立格式化活頁簿：ZIP 中央目錄格式無效。");
        }
        const nameLength = read16(view, offset + 28);
        const extraLength = read16(view, offset + 30);
        const commentLength = read16(view, offset + 32);
        const end = offset + 46 + nameLength + extraLength + commentLength;
        const name = utf8Decoder.decode(bytes.subarray(offset + 46, offset + 46 + nameLength));
        entries.push({
            name,
            nameBytes: bytes.slice(offset + 46, offset + 46 + nameLength),
            flags: read16(view, offset + 8),
            method: read16(view, offset + 10),
            versionNeeded: read16(view, offset + 6),
            time: read16(view, offset + 12),
            date: read16(view, offset + 14),
            crc: read32(view, offset + 16),
            compressedSize: read32(view, offset + 20),
            uncompressedSize: read32(view, offset + 24),
            localOffset: read32(view, offset + 42),
            centralRecord: bytes.slice(offset, end)
        });
        offset = end;
    }
    if (offset !== centralOffset + centralSize) {
        throw new Error("無法建立格式化活頁簿：ZIP 中央目錄長度不一致。");
    }
    return { entries, centralOffset };
}

async function transformBytes(bytes, StreamType, format) {
    const stream = new Blob([bytes]).stream().pipeThrough(new StreamType(format));
    return new Uint8Array(await new Response(stream).arrayBuffer());
}

async function readZipEntry(bytes, entry) {
    const compressed = readCompressedEntry(bytes, entry);
    if (entry.method === 0) return compressed;
    if (entry.method === 8) return transformBytes(compressed, DecompressionStream, "deflate-raw");
    throw new Error(`無法建立格式化活頁簿：不支援 ZIP 壓縮方式 ${entry.method}。`);
}

function readCompressedEntry(bytes, entry) {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const offset = entry.localOffset;
    if (read32(view, offset) !== ZIP_LOCAL_SIGNATURE) {
        throw new Error(`無法建立格式化活頁簿：ZIP 項目 ${entry.name} 格式無效。`);
    }
    const nameLength = read16(view, offset + 26);
    const extraLength = read16(view, offset + 28);
    const dataStart = offset + 30 + nameLength + extraLength;
    return bytes.slice(dataStart, dataStart + entry.compressedSize);
}

let crcTable;
function crc32(bytes) {
    if (!crcTable) {
        crcTable = Array.from({ length: 256 }, (_, value) => {
            let result = value;
            for (let bit = 0; bit < 8; bit += 1) {
                result = result & 1 ? 0xedb88320 ^ (result >>> 1) : result >>> 1;
            }
            return result >>> 0;
        });
    }
    let crc = 0xffffffff;
    for (const byte of bytes) crc = crcTable[(crc ^ byte) & 0xff] ^ (crc >>> 8);
    return (crc ^ 0xffffffff) >>> 0;
}

function createLocalRecord(nameBytes, compressed, metadata, offset) {
    const record = new Uint8Array(30 + nameBytes.length + compressed.length);
    const view = new DataView(record.buffer);
    write32(view, 0, ZIP_LOCAL_SIGNATURE);
    write16(view, 4, metadata.versionNeeded);
    write16(view, 6, metadata.flags);
    write16(view, 8, metadata.method);
    write16(view, 10, metadata.time);
    write16(view, 12, metadata.date);
    write32(view, 14, metadata.crc);
    write32(view, 18, compressed.length);
    write32(view, 22, metadata.uncompressedSize);
    write16(view, 26, nameBytes.length);
    write16(view, 28, 0);
    record.set(nameBytes, 30);
    record.set(compressed, 30 + nameBytes.length);
    const centralRecord = metadata.centralRecord.slice();
    const centralView = new DataView(centralRecord.buffer);
    write16(centralView, 8, metadata.flags);
    write16(centralView, 10, metadata.method);
    write16(centralView, 12, metadata.time);
    write16(centralView, 14, metadata.date);
    write32(centralView, 16, metadata.crc);
    write32(centralView, 20, compressed.length);
    write32(centralView, 24, metadata.uncompressedSize);
    write32(centralView, 42, offset);
    return { record, centralRecord };
}

function concatenate(parts) {
    const length = parts.reduce((total, part) => total + part.length, 0);
    const output = new Uint8Array(length);
    let offset = 0;
    for (const part of parts) {
        output.set(part, offset);
        offset += part.length;
    }
    return output;
}

async function replaceZipEntries(input, replacements) {
    const bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
    const { entries } = readZipEntries(bytes);
    const updated = new Map();
    for (const entry of entries) {
        if (!replacements.has(entry.name)) continue;
        const data = utf8Encoder.encode(replacements.get(entry.name));
        const compressed = await transformBytes(data, CompressionStream, "deflate-raw");
        updated.set(entry.name, {
            compressed,
            crc: crc32(data),
            uncompressedSize: data.length,
            method: 8,
            flags: 0x0800,
            time: 0,
            date: 0x21,
            versionNeeded: 20
        });
    }
    for (const name of replacements.keys()) {
        if (!updated.has(name)) throw new Error(`無法格式化活頁簿：缺少 ZIP 項目 ${name}。`);
    }

    const localRecords = [];
    const centralRecords = [];
    let nextOffset = 0;
    for (const entry of entries) {
        const replacement = updated.get(entry.name);
        const metadata = replacement
            ? { ...replacement, centralRecord: entry.centralRecord }
            : {
                ...entry,
                flags: entry.flags & ~0x0008,
                centralRecord: entry.centralRecord
            };
        const compressed = replacement?.compressed ?? readCompressedEntry(bytes, entry);
        const created = createLocalRecord(entry.nameBytes, compressed, metadata, nextOffset);
        localRecords.push(created.record);
        centralRecords.push(created.centralRecord);
        nextOffset += created.record.length;
    }
    const centralDirectory = concatenate(centralRecords);
    const endRecord = new Uint8Array(22);
    const endView = new DataView(endRecord.buffer);
    write32(endView, 0, ZIP_END_SIGNATURE);
    write16(endView, 4, 0);
    write16(endView, 6, 0);
    write16(endView, 8, entries.length);
    write16(endView, 10, entries.length);
    write32(endView, 12, centralDirectory.length);
    write32(endView, 16, nextOffset);
    write16(endView, 20, 0);
    return concatenate([...localRecords, centralDirectory, endRecord]);
}

function columnName(index) {
    let value = index;
    let result = "";
    while (value > 0) {
        const remainder = (value - 1) % 26;
        result = String.fromCharCode(65 + remainder) + result;
        value = Math.floor((value - 1) / 26);
    }
    return result;
}

function cellColumn(reference) {
    const letters = reference.match(/^[A-Z]+/);
    if (!letters) return Number.MAX_SAFE_INTEGER;
    return [...letters[0]].reduce((value, letter) => value * 26 + letter.charCodeAt(0) - 64, 0);
}

function setCellStyle(cellXml, styleId) {
    const end = cellXml.indexOf(">");
    const opening = cellXml.slice(0, end + 1);
    const selfClosing = /\/>$/.test(opening);
    let attributes = opening
        .slice(0, selfClosing ? -2 : -1)
        .replace(/\s+s="[^"]*"/g, "");
    attributes += ` s="${styleId}"`;
    const body = selfClosing ? "" : cellXml.slice(end + 1, -4);
    return `<c${attributes.slice(2)}>${body}</c>`;
}

function setRowHeight(opening, height) {
    if (!height) return opening;
    let attributes = opening.slice(4, -1).replace(/\s+ht="[^"]*"/g, "").replace(/\s+customHeight="[^"]*"/g, "");
    attributes += ` ht="${height}" customHeight="1"`;
    return `<row ${attributes}>`;
}

function formatRow(rowNumber, innerXml, attributes, rowStyle, columnCount) {
    const cells = new Map();
    const cellPattern = /<c\b[^>]*(?:\/>|>[\s\S]*?<\/c>)/g;
    let match;
    while ((match = cellPattern.exec(innerXml))) {
        const reference = match[0].match(/\br="([A-Z]+\d+)"/)?.[1];
        if (reference) cells.set(reference, match[0]);
    }
    const otherXml = innerXml.replace(cellPattern, "");
    if (otherXml.trim()) throw new Error("無法格式化活頁簿：工作表資料列包含不支援的 XML。");

    const formatted = [];
    for (let column = 1; column <= columnCount; column += 1) {
        const reference = `${columnName(column)}${rowNumber}`;
        const styleId = rowStyle.cells?.[column] ?? rowStyle.styleId;
        const existing = cells.get(reference);
        formatted.push(existing ? setCellStyle(existing, styleId) : `<c r="${reference}" s="${styleId}" t="str"></c>`);
        cells.delete(reference);
    }
    for (const [reference, cellXml] of cells) {
        const styleId = rowStyle.cells?.[cellColumn(reference)];
        formatted.push(styleId === undefined ? cellXml : setCellStyle(cellXml, styleId));
    }
    formatted.sort((left, right) => {
        const leftRef = left.match(/\br="([A-Z]+\d+)"/)?.[1] ?? "";
        const rightRef = right.match(/\br="([A-Z]+\d+)"/)?.[1] ?? "";
        return cellColumn(leftRef) - cellColumn(rightRef);
    });
    const opening = setRowHeight(`<row ${attributes}>`, rowStyle.height);
    return `${opening}${formatted.join("")}</row>`;
}

function styleWorksheetXml(xml, sheetStyle) {
    const sheetDataPattern = /<sheetData(?:\s[^>]*)?>[\s\S]*?<\/sheetData>/g;
    const matches = xml.match(sheetDataPattern);
    if (!matches || matches.length !== 1) throw new Error("無法格式化活頁簿：工作表資料區格式無效。");
    const opening = matches[0].match(/^<sheetData(?:\s[^>]*)?>/)?.[0] ?? "<sheetData>";
    const inner = matches[0].slice(opening.length, -"</sheetData>".length);
    const rowPattern = /<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g;
    const rows = new Map();
    let match;
    while ((match = rowPattern.exec(inner))) {
        const rowNumber = Number(match[1].match(/\br="(\d+)"/)?.[1]);
        if (!Number.isInteger(rowNumber)) continue;
        rows.set(rowNumber, { attributes: match[1], innerXml: match[2] ?? "" });
    }
    for (const rowNumber of Object.keys(sheetStyle.rows).map(Number)) {
        if (!rows.has(rowNumber)) rows.set(rowNumber, { attributes: `r="${rowNumber}"`, innerXml: "" });
    }
    const formattedRows = [...rows.entries()]
        .sort(([left], [right]) => left - right)
        .map(([rowNumber, row]) => {
            const rowStyle = sheetStyle.rows[rowNumber];
            if (!rowStyle) return `<row ${row.attributes}>${row.innerXml}</row>`;
            return formatRow(
                rowNumber,
                row.innerXml,
                row.attributes,
                rowStyle,
                rowStyle.columnCount ?? sheetStyle.columnCount
            );
        });
    const styledSheetData = `${opening}${formattedRows.join("")}</sheetData>`;
    return xml.replace(sheetDataPattern, styledSheetData);
}

function addFreezePane(xml, freezePane) {
    if (!freezePane) return xml;
    const pane = freezePane.xSplit && freezePane.ySplit
        ? "bottomRight"
        : freezePane.xSplit ? "topRight" : "bottomLeft";
    const topLeftCell = `${columnName(freezePane.xSplit + 1)}${freezePane.ySplit + 1}`;
    const sheetViews = `<sheetViews><sheetView workbookViewId="0"><pane xSplit="${freezePane.xSplit}" ySplit="${freezePane.ySplit}" topLeftCell="${topLeftCell}" activePane="${pane}" state="frozen"/><selection pane="${pane}" activeCell="${topLeftCell}" sqref="${topLeftCell}"/></sheetView></sheetViews>`;
    if (/<sheetViews\b[\s\S]*?<\/sheetViews>/.test(xml)) {
        return xml.replace(/<sheetViews\b[\s\S]*?<\/sheetViews>/, sheetViews);
    }
    const insertBefore = xml.search(/<(?:sheetFormatPr|cols|sheetData)\b/);
    if (insertBefore < 0) throw new Error("無法格式化活頁簿：找不到工作表檢視位置。");
    return `${xml.slice(0, insertBefore)}${sheetViews}${xml.slice(insertBefore)}`;
}

function addStatusFormatting(xml, ranges) {
    if (!ranges?.length) return xml;
    if (/<conditionalFormatting\b/.test(xml)) {
        throw new Error("無法格式化活頁簿：工作表已包含條件格式。");
    }
    const formatting = ranges.map((range, index) => {
        if (!/^[A-Z]+\d+:[A-Z]+\d+$/.test(range)) {
            throw new Error("無法格式化活頁簿：狀態欄範圍無效。");
        }
        const firstCell = range.split(":")[0];
        const priority = index * 3 + 1;
        return `<conditionalFormatting sqref="${range}">` +
            `<cfRule type="expression" dxfId="0" priority="${priority}"><formula>OR(${firstCell}="PASS",${firstCell}="已完成")</formula></cfRule>` +
            `<cfRule type="expression" dxfId="1" priority="${priority + 1}"><formula>${firstCell}="FAIL"</formula></cfRule>` +
            `<cfRule type="expression" dxfId="2" priority="${priority + 2}"><formula>OR(LEFT(${firstCell},7)="WARNING",${firstCell}="尚未完成")</formula></cfRule>` +
            `</conditionalFormatting>`;
    }).join("");
    const insertBefore = xml.search(/<(?:dataValidations|hyperlinks|printOptions|pageMargins|pageSetup|headerFooter|rowBreaks|colBreaks|customProperties|cellWatches|ignoredErrors|smartTags|drawing|legacyDrawing|legacyDrawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst)\b|<\/worksheet>/);
    if (insertBefore < 0) throw new Error("無法格式化活頁簿：找不到條件格式位置。");
    return `${xml.slice(0, insertBefore)}${formatting}${xml.slice(insertBefore)}`;
}

function addCalculationSettings(xml) {
    if (/<calcPr\b/.test(xml)) throw new Error("無法格式化活頁簿：已有重算設定。");
    const insertBefore = xml.search(/<(?:oleSize|customWorkbookViews|pivotCaches|smartTagPr|smartTagTypes|webPublishing|fileRecoveryPr|webPublishObjects|extLst)\b|<\/workbook>/);
    if (insertBefore < 0) throw new Error("無法格式化活頁簿：找不到重算設定位置。");
    return `${xml.slice(0, insertBefore)}<calcPr calcMode="auto" fullCalcOnLoad="1" forceFullCalc="1"/>${xml.slice(insertBefore)}`;
}

export async function writeStyledWorkbook(XLSX, workbook, stylePlan) {
    if (!XLSX?.write || !stylePlan?.sheets?.length) throw new Error("Excel 格式化元件尚未載入。");
    if (typeof CompressionStream === "undefined" || typeof DecompressionStream === "undefined") {
        throw new Error("此瀏覽器不支援本機 Excel 格式化，請使用較新版本的 Edge 或 Chrome。");
    }
    const output = XLSX.write(workbook, { bookType: "xlsx", type: "array", compression: true });
    const bytes = output instanceof Uint8Array ? output : new Uint8Array(output);
    const { entries } = readZipEntries(bytes);
    const replacements = new Map([["xl/styles.xml", STYLES_XML]]);
    const workbookEntry = entries.find((item) => item.name === "xl/workbook.xml");
    if (!workbookEntry) throw new Error("無法格式化活頁簿：找不到活頁簿設定。");
    const workbookXml = utf8Decoder.decode(await readZipEntry(bytes, workbookEntry));
    replacements.set("xl/workbook.xml", addCalculationSettings(workbookXml));
    for (let index = 0; index < stylePlan.sheets.length; index += 1) {
        const entryName = `xl/worksheets/sheet${index + 1}.xml`;
        const entry = entries.find((item) => item.name === entryName);
        if (!entry) throw new Error(`無法格式化活頁簿：找不到工作表 ${index + 1}。`);
        let xml = utf8Decoder.decode(await readZipEntry(bytes, entry));
        xml = styleWorksheetXml(xml, stylePlan.sheets[index]);
        xml = addFreezePane(xml, stylePlan.sheets[index].freezePane);
        xml = addStatusFormatting(xml, stylePlan.sheets[index].statusRanges);
        replacements.set(entryName, xml);
    }
    return replaceZipEntries(bytes, replacements);
}
