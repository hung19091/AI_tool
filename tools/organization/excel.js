import { FIELD_DEFINITIONS, detectHeaderRow, detectColumnMapping, normalizeCode, parseDate, withReactivationHint } from "./core.js";
import { writeStyledWorkbook } from "./xlsx-style.js";

export { writeStyledWorkbook };

export const MAX_FILE_BYTES = 15 * 1024 * 1024;
export const MAX_ROWS_PER_SHEET = 10000;
export const MAX_COLUMNS_PER_SHEET = 200;
const MAX_MERGES_PER_SHEET = 5000;

export function validateExcelFile(file) {
    if (!file || typeof file.name !== "string" || !file.name.toLowerCase().endsWith(".xlsx")) {
        throw new Error("僅支援 .xlsx 檔案；不接受巨集活頁簿或其他格式。");
    }
    if (!Number.isFinite(file.size) || file.size <= 0) throw new Error("檔案為空或大小無效。");
    if (file.size > MAX_FILE_BYTES) throw new Error("檔案超過 15 MB 上限。");
}

function visibleSheetNames(workbook) {
    const metadata = new Map((workbook.Workbook?.Sheets ?? []).map((sheet) => [sheet.name, sheet.Hidden]));
    return workbook.SheetNames.filter((name) => metadata.get(name) !== 1 && metadata.get(name) !== 2);
}

function mergeMaster(sheet, row, column, merges) {
    for (const merge of merges) {
        if (row >= merge.s.r && row <= merge.e.r && column >= merge.s.c && column <= merge.e.c) {
            return { r: merge.s.r, c: merge.s.c };
        }
    }
    return { r: row, c: column };
}

function readCell(sheet, row, column, merges, XLSX) {
    const location = mergeMaster(sheet, row, column, merges);
    const cell = sheet[XLSX.utils.encode_cell(location)];
    if (!cell || cell.f !== undefined) return { value: "", formula: Boolean(cell?.f) };
    if (cell.t === "e") return { value: "", formula: false, error: true };
    if (cell.v === undefined || cell.v === null) return { value: "", formula: false };
    return { value: cell.v, formula: false, error: false, display: cell.w };
}

function headerValue(sheet, row, column, merges, XLSX) {
    const cell = readCell(sheet, row, column, merges, XLSX);
    if (cell.formula) return "";
    return String(cell.display ?? cell.value ?? "").trim();
}

export function readHeaderRow(profile, rowNumber, XLSX) {
    if (!Number.isInteger(rowNumber) || rowNumber < profile.range.s.r + 1 || rowNumber > profile.range.e.r + 1) {
        throw new Error("表頭列號超出工作表範圍。");
    }
    const row = rowNumber - 1;
    const headers = [];
    for (let column = profile.range.s.c; column <= profile.range.e.c; column += 1) {
        headers.push(headerValue(profile.worksheet, row, column, profile.merges, XLSX));
    }
    return headers;
}

function sheetProfile(name, worksheet, XLSX, hidden) {
    const rangeRef = worksheet["!ref"];
    if (!rangeRef) return { name, hidden, error: "工作表沒有可讀取的儲存格。", include: false };
    const range = XLSX.utils.decode_range(rangeRef);
    const rowCount = range.e.r - range.s.r + 1;
    const columnCount = range.e.c - range.s.c + 1;
    if (rowCount > MAX_ROWS_PER_SHEET || columnCount > MAX_COLUMNS_PER_SHEET) {
        return { name, hidden, error: `工作表超過 ${MAX_ROWS_PER_SHEET} 列或 ${MAX_COLUMNS_PER_SHEET} 欄上限。`, include: false };
    }
    const merges = worksheet["!merges"] ?? [];
    if (merges.length > MAX_MERGES_PER_SHEET) {
        return { name, hidden, error: `合併儲存格數量超過 ${MAX_MERGES_PER_SHEET} 個上限。`, include: false };
    }
    const headerRows = [];
    const lastHeaderRow = Math.min(range.e.r, range.s.r + 29);
    for (let row = range.s.r; row <= lastHeaderRow; row += 1) {
        const headers = [];
        for (let column = range.s.c; column <= range.e.c; column += 1) {
            headers.push(headerValue(worksheet, row, column, merges, XLSX));
        }
        headerRows.push({ rowNumber: row + 1, headers, mapping: detectColumnMapping(headers) });
    }
    const detected = detectHeaderRow(headerRows.map((row) => row.headers), headerRows[0]?.rowNumber ?? 1);
    const selected = headerRows.find((row) => row.rowNumber === detected?.rowNumber);
    return {
        name,
        hidden,
        worksheet,
        range,
        merges,
        headerRowNumber: selected?.rowNumber ?? range.s.r + 1,
        headers: selected?.headers ?? [],
        mapping: selected?.mapping ?? Object.fromEntries(FIELD_DEFINITIONS.map(({ key }) => [key, null])),
        include: !hidden && Boolean(detected?.hasRequired),
        error: ""
    };
}

export async function inspectWorkbook(file, XLSX) {
    validateExcelFile(file);
    if (!XLSX?.read || !XLSX?.utils?.decode_range) throw new Error("Excel 解析元件尚未載入。");
    const data = await file.arrayBuffer();
    const workbook = XLSX.read(data, {
        type: "array",
        cellDates: true,
        cellFormula: true,
        bookVBA: false,
        bookFiles: false,
        bookDeps: false
    });
    const hidden = new Set(workbook.SheetNames.filter((name) => !visibleSheetNames(workbook).includes(name)));
    const sheets = visibleSheetNames(workbook).map((name) => sheetProfile(name, workbook.Sheets[name], XLSX, hidden.has(name)));
    if (sheets.length === 0) throw new Error("活頁簿沒有可分析的可見工作表。");
    return { workbook, sheets };
}

export function mappingIssues(mapping) {
    const issues = [];
    for (const key of ["code", "name"]) {
        if (!Number.isInteger(mapping[key])) {
            issues.push(`請指定「${FIELD_DEFINITIONS.find((field) => field.key === key).label}」欄位。`);
        }
    }
    const chosen = Object.entries(mapping).filter(([, index]) => Number.isInteger(index));
    const duplicateColumns = chosen.filter(([, index], position) => chosen.findIndex(([, other]) => other === index) !== position);
    if (duplicateColumns.length) issues.push("不同資料欄位不可重複指定同一個 Excel 欄。");
    return issues;
}

function readMappedValue(sheet, row, column, profile, XLSX) {
    if (!Number.isInteger(column)) return { value: "", formula: false };
    return readCell(sheet, row, column + profile.range.s.c, profile.merges, XLSX);
}

export function readSheetRecords(profile, mapping, sourceFile, XLSX) {
    const issues = mappingIssues(mapping);
    if (issues.length) throw new Error(`${profile.name}：${issues.join(" ")}`);
    const headerRow = profile.headerRowNumber - 1;
    const records = [];
    for (let row = Math.max(profile.range.s.r, headerRow + 1); row <= profile.range.e.r; row += 1) {
        const cells = [];
        for (let column = profile.range.s.c; column <= profile.range.e.c; column += 1) {
            cells.push(readCell(profile.worksheet, row, column, profile.merges, XLSX));
        }
        if (cells.every((cell) => cell.value === "" && !cell.formula && !cell.error)) continue;
        const warnings = [];
        if (cells.some((cell) => cell.formula)) {
            warnings.push("此來源列包含公式；公式未執行，公式儲存格不採用快取值。");
        }
        if (cells.some((cell) => cell.error)) {
            warnings.push("此來源列包含 Excel 錯誤值；錯誤儲存格不採用。");
        }
        const readField = (field) => {
            const result = readMappedValue(profile.worksheet, row, mapping[field], profile, XLSX);
            if (result.formula) warnings.push(`${FIELD_DEFINITIONS.find((item) => item.key === field)?.label ?? field} 儲存格是公式；公式未執行且不採用快取值。`);
            return field === "code" || field === "parentCode"
                ? (result.display ?? result.value)
                : result.value;
        };
        const codeValue = readField("code");
        const nameValue = readField("name");
        const dateValues = {};
        for (const field of ["changeDate", "effectiveDate", "endDate"]) {
            const parsed = parseDate(readField(field));
            dateValues[field] = parsed.value;
            if (parsed.invalid) warnings.push(`${FIELD_DEFINITIONS.find((item) => item.key === field).label} 無法解析。`);
        }
        const originalCode = codeValue instanceof Date ? "" : String(codeValue ?? "").trim();
        const unitName = nameValue instanceof Date ? "" : String(nameValue ?? "").trim();
        const parentValue = readField("parentCode");
        const remarkValue = readField("remark");
        const headers = profile.headers ?? [];
        const sourceFields = cells.map((cell, index) => ({
            header: headers[index] || `欄 ${profile.range.s.c + index + 1}`,
            value: cell.formula || cell.error ? "" : cell.value instanceof Date
                ? cell.value.toISOString().slice(0, 10)
                : String(cell.display ?? cell.value ?? "").trim(),
            formula: cell.formula
        }));
        records.push({
            id: `${sourceFile}\u0000${profile.name}\u0000${row + 1}`,
            sourceFile,
            sourceSheet: profile.name,
            sourceRow: row + 1,
            originalCode,
            correctedCode: originalCode,
            normalizedCode: normalizeCode(originalCode),
            unitName,
            system: String(readField("system") ?? ""),
            group: String(readField("group") ?? ""),
            changeDate: dateValues.changeDate,
            effectiveDate: dateValues.effectiveDate,
            endDate: dateValues.endDate,
            endDateFieldPresent: Number.isInteger(mapping.endDate),
            parentCode: parentValue instanceof Date ? "" : String(parentValue ?? "").trim(),
            parentUnit: String(readField("parentUnit") ?? "").trim(),
            remark: remarkValue instanceof Date ? "" : String(remarkValue ?? "").trim(),
            sourceFields,
            parseWarnings: [...new Set(warnings)]
        });
    }
    return records;
}

function safeText(value) {
    const text = String(value ?? "");
    return /^[\u0000-\u0020]*[=+\-@]/.test(text) ? `'${text}` : text;
}

function textCell(value) {
    return { t: "s", v: safeText(value) };
}

function recordReference(record) {
    return record ? `${record.sourceFile} / ${record.sourceSheet}!${record.sourceRow}` : "";
}

function sourceKey(record) {
    return record ? `${record.sourceFile}|${record.sourceSheet}|${record.sourceRow}` : "";
}

function formulaCell(formula, type = "str") {
    return { t: type, f: formula, v: type === "n" ? 0 : "" };
}

export function exportWorkbook(XLSX, records, rows, checks, year) {
    if (!XLSX?.utils?.aoa_to_sheet || !XLSX?.writeFile) throw new Error("Excel 匯出元件尚未載入。");
    const mappingHeaders = [
        "舊單位代號", "舊單位名稱", "新單位代號", "新單位名稱", "對照判定", "SmartFlow換碼",
        "說明", "新單位備註", "舊單位備註",
        "未分類來源", "舊單位來源", "新單位來源",
        "舊來源識別", "新來源識別", "未分類來源識別",
        "多個舊單位指向同一新單位(公式)", "一個舊單位指向多個新單位(公式)", "人工確認(公式)", "資料衝突(公式)"
    ];
    const sortedRows = rows
        .map((row, index) => ({ row, index }))
        .sort((left, right) => Number(left.row.smartFlowUnchanged) - Number(right.row.smartFlowUnchanged) || left.index - right.index)
        .map(({ row }) => row);
    const mappingSheet = XLSX.utils.aoa_to_sheet([mappingHeaders]);
    for (const row of sortedRows) {
        const suggestedOldRecord = row.unclassifiedRecord && row.suggestedRole === "old"
            ? row.unclassifiedRecord
            : null;
        const suggestedNewRecord = row.unclassifiedRecord && row.suggestedRole === "new"
            ? row.unclassifiedRecord
            : null;
        const oldRecord = row.oldRecord ?? suggestedOldRecord;
        const newRecord = row.newRecord ?? suggestedNewRecord;
        const dataRow = [
            oldRecord ? oldRecord.normalizedCode || (suggestedOldRecord ? "（無代號）" : "") : "",
            oldRecord ? oldRecord.unitName || (suggestedOldRecord ? "（無名稱）" : "") : "",
            newRecord ? newRecord.normalizedCode || (suggestedNewRecord ? "（無代號）" : "") : "",
            newRecord ? newRecord.unitName || (suggestedNewRecord ? "（無名稱）" : "") : "",
            row.judgment,
            withReactivationHint(row, year, row.smartFlowUnchanged
                ? "免換碼"
                : row.oldRecord && row.newRecord
                    ? "需確認／換碼"
                    : row.renameWithoutSource ? "更名；舊代號待確認" : ""),
            row.reason,
            newRecord?.remark ?? "",
            oldRecord?.remark ?? "",
            recordReference(row.unclassifiedRecord),
            recordReference(row.oldRecord),
            recordReference(row.newRecord),
            sourceKey(row.oldRecord),
            sourceKey(row.newRecord),
            sourceKey(row.unclassifiedRecord),
            "",
            "",
            row.confirmed ? "是" : "否",
            row.conflict ? "是" : "否"
        ];
        XLSX.utils.sheet_add_aoa(mappingSheet, [dataRow.map(safeText)], { origin: -1 });
    }
    const mappingLast = Math.max(2, sortedRows.length + 1);
    for (let index = 0; index < sortedRows.length; index += 1) {
        const excelRow = index + 2;
        mappingSheet[`P${excelRow}`] = formulaCell(`IF(AND(A${excelRow}<>"",C${excelRow}<>""),IF(COUNTIFS($C$2:$C$${mappingLast},C${excelRow},$A$2:$A$${mappingLast},"<>")>1,1,0),0)`, "n");
        mappingSheet[`Q${excelRow}`] = formulaCell(`IF(AND(A${excelRow}<>"",C${excelRow}<>""),IF(COUNTIFS($A$2:$A$${mappingLast},A${excelRow},$C$2:$C$${mappingLast},"<>")>1,1,0),0)`, "n");
    }
    const mappingWidths = [17, 43, 17, 43, 31, 18, 74, 56, 56, 40, 40, 40];
    mappingSheet["!cols"] = mappingHeaders.map((header, index) => ({
        wch: mappingWidths[index] ?? 14,
        hidden: index >= 12
    }));
    mappingSheet["!autofilter"] = { ref: `A1:L${mappingLast}` };
    mappingSheet["!freeze"] = { xSplit: 2, ySplit: 1 };

    const mappingStyleRows = {
        1: { styleId: 1, height: 28, columnCount: 12 }
    };
    const mappingRowStyle = (row, index) => {
        if (row.conflict || row.judgment === "資料衝突" || (row.oldRecord && !row.newRecord && !row.unclassifiedRecord)) return 2;
        if (row.smartFlowUnchanged) return 7;
        if (row.unclassifiedRecord || row.judgment === "疑似對應" || row.judgment === "名稱相同候選" ||
            row.judgment === "人工待確認" || (row.oldRecord && row.newRecord && !row.confirmed)) return 5;
        if (row.newRecord && !row.oldRecord) return 6;
        return index % 2 === 0 ? 3 : 4;
    };
    sortedRows.forEach((row, index) => {
        mappingStyleRows[index + 2] = { styleId: mappingRowStyle(row, index), height: 35 };
    });

    const testHeaderRow = 13;
    const testHeaders = ["來源工作表", "來源列號", "原始單位代號", "單位名稱", "正規化代號", "對照表是否包含", "是否重複", "是否已處理", "測試結果", "來源識別", "新舊分類", "資料衝突"];
    const testSheet = XLSX.utils.aoa_to_sheet([
        ["組織單位異動－Excel 測試"],
        ["異動年度", year],
        ["公式不會執行上傳檔案中的公式；本工作表公式僅檢查匯出結果。"],
        [],
        ["完整性檢查", "結果", "說明"],
        ...checks.map(() => ["", "", ""]),
        [],
        testHeaders
    ]);
    const rowsByRecordId = new Map(records.map((record) => [record.id, []]));
    for (const row of sortedRows) {
        for (const record of rowRecords(row)) {
            rowsByRecordId.get(record.id)?.push(row);
        }
    }
    const codeCounts = new Map();
    for (const record of records) {
        if (record.normalizedCode) codeCounts.set(record.normalizedCode, (codeCounts.get(record.normalizedCode) ?? 0) + 1);
    }
    const testRowResults = records.map((record) => {
        const relatedRows = rowsByRecordId.get(record.id) ?? [];
        const duplicate = Boolean(record.normalizedCode && codeCounts.get(record.normalizedCode) > 1);
        const included = relatedRows.length > 0;
        const processed = record.role === "old" || record.role === "new";
        const conflict = relatedRows.some((row) => row.conflict) || record.parseWarnings?.length > 0;
        if (!record.normalizedCode || !record.unitName || !included) return "FAIL";
        if (duplicate || !processed || conflict) return "WARNING";
        return "PASS";
    });
    const testRows = records.map((record) => {
        const role = record.role ?? "";
        const conflict = (rowsByRecordId.get(record.id) ?? []).some((row) => row.conflict) || record.parseWarnings?.length > 0;
        return [
            record.sourceSheet,
            record.sourceRow,
            safeText(record.originalCode),
            safeText(record.unitName),
            safeText(record.normalizedCode),
            "",
            "",
            "",
            "",
            safeText(sourceKey(record)),
            safeText(role),
            conflict ? "是" : "否"
        ];
    });
    if (testRows.length) XLSX.utils.sheet_add_aoa(testSheet, testRows, { origin: `A${testHeaderRow + 1}` });
    const firstTestDataRow = testHeaderRow + 1;
    const lastTestDataRow = Math.max(firstTestDataRow, testHeaderRow + records.length);
    for (let index = 0; index < records.length; index += 1) {
        const row = firstTestDataRow + index;
        testSheet[`F${row}`] = formulaCell(`IF(COUNTIF('單位舊新對照'!$M:$O,J${row})>0,"是","否")`);
        testSheet[`G${row}`] = formulaCell(`IF(E${row}="","否",IF(COUNTIF($E$${firstTestDataRow}:$E$${lastTestDataRow},E${row})>1,"是","否"))`);
        testSheet[`H${row}`] = formulaCell(`IF(OR(K${row}="old",K${row}="new"),"是","否")`);
        testSheet[`I${row}`] = formulaCell(`IF(OR(E${row}="",D${row}=""),"FAIL",IF(F${row}="否","FAIL",IF(OR(G${row}="是",H${row}="否",L${row}="是"),"WARNING","PASS")))`);
    }
    const summaryRows = [
        ["來源代號涵蓋", `IF(COUNTIF(I${firstTestDataRow}:I${lastTestDataRow},"FAIL")=0,"PASS","FAIL")`, "逐筆確認必要代號、名稱及來源資料出現在整理結果。"],
        ["重複代號", `IF(COUNTIF(G${firstTestDataRow}:G${lastTestDataRow},"是")=0,"PASS","FAIL")`, "任何重複代號均標示 FAIL，不自動消解。"],
        ["未處理來源資料", `IF(COUNTIF(H${firstTestDataRow}:H${lastTestDataRow},"否")=0,"PASS","FAIL")`, "有待分類資料時標示 FAIL；代號、名稱缺漏或來源未涵蓋由「來源代號涵蓋」檢查。"],
        ["多個舊單位指向同一新單位", `IF(SUM('單位舊新對照'!$P$2:$P$${mappingLast})=0,"PASS","WARNING")`, "存在時需人工確認，不假設一對一。"],
        ["一個舊單位指向多個新單位", `IF(SUM('單位舊新對照'!$Q$2:$Q$${mappingLast})=0,"PASS","WARNING")`, "存在時需人工確認，不假設一對一。"],
        ["尚未確認的衝突", `IF(OR(COUNTIF('單位舊新對照'!$R$2:$R$${mappingLast},"否")>0,COUNTIF('單位舊新對照'!$S$2:$S$${mappingLast},"是")>0),"WARNING","PASS")`, "有未確認配對、無對應結果或資料衝突時標示 WARNING。"]
    ];
    for (let index = 0; index < summaryRows.length; index += 1) {
        const row = 6 + index;
        const [label, formula, detail] = summaryRows[index];
        testSheet[`A${row}`] = textCell(label);
        testSheet[`B${row}`] = formulaCell(formula);
        testSheet[`C${row}`] = textCell(detail);
    }
    const testWidths = [14, 18, 49, 20, 20, 20, 24, 20, 28];
    testSheet["!cols"] = testHeaders.map((header, index) => ({
        wch: testWidths[index] ?? 14,
        hidden: index >= 9
    }));
    testSheet["!autofilter"] = { ref: `A${testHeaderRow}:I${lastTestDataRow}` };
    testSheet["!freeze"] = { xSplit: 3, ySplit: testHeaderRow };
    testSheet["!merges"] = [
        XLSX.utils.decode_range("A1:L1"),
        XLSX.utils.decode_range("A3:L3")
    ];
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, mappingSheet, "單位舊新對照");
    XLSX.utils.book_append_sheet(workbook, testSheet, "Excel測試");
    workbook.Workbook ??= {};
    workbook.Workbook.CalcPr = { fullCalcOnLoad: true, forceFullCalc: true };
    const testStyleRows = {
        1: { styleId: 1, height: 28 },
        2: { styleId: 8, height: 22 },
        3: { styleId: 8, height: 22 },
        4: { styleId: 8, height: 12 },
        5: { styleId: 1, height: 26, columnCount: 3 },
        12: { styleId: 8, height: 12 },
        [testHeaderRow]: { styleId: 1, height: 28 }
    };
    checks.forEach((check, index) => {
        const resultStyle = check.status === "FAIL" ? 2 : check.status === "WARNING" ? 5 : 7;
        testStyleRows[index + 6] = { styleId: 8, height: 30, columnCount: 3, cells: { 2: resultStyle } };
    });
    testRowResults.forEach((result, index) => {
        const resultStyle = result === "FAIL" ? 2 : result === "WARNING" ? 5 : 7;
        testStyleRows[testHeaderRow + index + 1] = {
            styleId: index % 2 === 0 ? 3 : 4,
            height: 35,
            cells: { 9: resultStyle }
        };
    });
    return {
        workbook,
        stylePlan: {
            sheets: [
                { columnCount: 12, rows: mappingStyleRows, freezePane: { xSplit: 2, ySplit: 1 } },
                { columnCount: 12, rows: testStyleRows, freezePane: { xSplit: 3, ySplit: testHeaderRow } }
            ]
        }
    };
}

function rowRecords(row) {
    return [row.oldRecord, row.newRecord, row.unclassifiedRecord].filter(Boolean);
}
