import { existsSync, readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { describe, expect, it } from "vitest";
import XLSX from "xlsx";
import {
    analyzeRecords,
    createEffectiveRecords,
    detectColumnMapping,
    pairHasConflict,
    parseDate,
    runIntegrityChecks,
    summarize,
    withReactivationHint
} from "../tools/organization/core.js";
import { exportWorkbook, inspectWorkbook, readHeaderRow, readSheetRecords, writeStyledWorkbook } from "../tools/organization/excel.js";

function record(id, code, name, side, extra = {}) {
    return {
        id,
        sourceFile: "synthetic.xlsx",
        sourceSheet: "Changes",
        sourceRow: Number(id.replace(/\D/g, "")) + 1,
        originalCode: code,
        correctedCode: code,
        normalizedCode: code.toUpperCase(),
        unitName: name,
        changeDate: side === "old" || side === "new" ? "2027-01-01" : "",
        effectiveDate: side === "new" ? "2027-01-01" : "2024-01-01",
        endDate: side === "old" ? "2026-12-31" : "",
        endDateFieldPresent: true,
        parentCode: "",
        remark: "",
        parseWarnings: [],
        ...extra
    };
}

function makeFile(data, name = "synthetic.xlsx") {
    const bytes = data instanceof Uint8Array ? data : new Uint8Array(data);
    return new File([bytes], name, {
        type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    });
}

function expectZipEntriesToBeFullyIndexed(bytes) {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    let endOffset = -1;
    for (let offset = bytes.length - 22; offset >= Math.max(0, bytes.length - 22 - 0xffff); offset -= 1) {
        if (view.getUint32(offset, true) === 0x06054b50) {
            endOffset = offset;
            break;
        }
    }
    expect(endOffset).toBeGreaterThanOrEqual(0);
    const entryCount = view.getUint16(endOffset + 10, true);
    const centralSize = view.getUint32(endOffset + 12, true);
    const centralOffset = view.getUint32(endOffset + 16, true);
    const centralOffsets = new Set();
    let offset = centralOffset;
    for (let index = 0; index < entryCount; index += 1) {
        expect(view.getUint32(offset, true)).toBe(0x02014b50);
        centralOffsets.add(view.getUint32(offset + 42, true));
        offset += 46 + view.getUint16(offset + 28, true) +
            view.getUint16(offset + 30, true) + view.getUint16(offset + 32, true);
    }
    expect(offset).toBe(centralOffset + centralSize);
    expect(centralOffsets.size).toBe(entryCount);

    const localOffsets = new Set();
    offset = 0;
    while (offset < centralOffset) {
        expect(view.getUint32(offset, true)).toBe(0x04034b50);
        expect(view.getUint16(offset + 6, true) & 0x0008).toBe(0);
        localOffsets.add(offset);
        offset += 30 + view.getUint16(offset + 26, true) +
            view.getUint16(offset + 28, true) + view.getUint32(offset + 18, true);
    }
    expect(offset).toBe(centralOffset);
    expect(localOffsets.size).toBe(entryCount);
    expect(localOffsets).toEqual(centralOffsets);
}

function workbookXmlEntry(bytes, path) {
    const zip = XLSX.CFB.read(bytes, { type: "array" });
    const index = zip.FullPaths.findIndex((entry) => entry.endsWith(path));
    expect(index).toBeGreaterThanOrEqual(0);
    return new TextDecoder().decode(zip.FileIndex[index].content);
}

describe("組織單位異動比對核心", () => {
    it("前六碼相同時標示 SmartFlow 免換碼，並保留名稱差異待確認", () => {
        const analysis = analyzeRecords([
            record("r1", "260201", "舊單位", "old"),
            record("r2", "260201A", "新單位", "new")
        ], 2027);

        expect(analysis.rows).toHaveLength(1);
        expect(analysis.rows[0].judgment).toBe("SmartFlow免換碼");
        expect(analysis.rows[0].smartFlowUnchanged).toBe(true);
        expect(analysis.rows[0].confirmed).toBe(false);
    });

    it("唯一且存在的備註指定代號建立明確對應", () => {
        const analysis = analyzeRecords([
            record("r1", "610340", "舊單位", "old", { remark: "裁撤，改隸更為680402" }),
            record("r2", "680402", "新單位", "new")
        ], 2027);

        expect(analysis.rows).toHaveLength(1);
        expect(analysis.rows[0].judgment).toBe("明確對應");
        expect(analysis.rows[0].confirmed).toBe(true);
    });

    it("舊單位備註唯一指定有效新單位名稱時建立明確對應", () => {
        const analysis = analyzeRecords([
            record("r1", "610340", "舊單位", "old", { remark: "裁撤，改隸更為 資訊治理部數據工程科" }),
            record("r2", "680402", "資訊治理部數據工程科", "new")
        ], 2027);

        expect(analysis.rows).toHaveLength(1);
        expect(analysis.rows[0].judgment).toBe("明確對應");
        expect(analysis.rows[0].confirmed).toBe(true);
        expect(analysis.rows[0].reason).toContain("明確指定新單位名稱");
    });

    it("備註名稱對應多筆新單位時不得自動配對", () => {
        const analysis = analyzeRecords([
            record("r1", "610340", "舊單位", "old", { remark: "裁撤，改隸更為資訊治理部數據工程科" }),
            record("r2", "680402", "資訊治理部數據工程科", "new"),
            record("r3", "680403", "資訊治理部數據工程科", "new")
        ], 2027);

        expect(analysis.rows.some((row) => row.oldRecord && row.newRecord)).toBe(false);
        expect(analysis.rows.every((row) => !row.confirmed)).toBe(true);
        expect(analysis.rows.find((row) => row.oldRecord)?.reason).toContain("有多筆同名單位");
        expect(analysis.records.every((item) => item.explicitMappingConflict)).toBe(true);
    });

    it("明確指定代號找不到及多個來源指定同一目標時標記明確衝突", () => {
        const missing = analyzeRecords([
            record("r1", "610340", "舊單位甲", "old", { remark: "改隸更為680402" })
        ], 2027);
        expect(missing.records[0].explicitMappingConflict).toBe(true);

        const shared = analyzeRecords([
            record("r1", "610340", "舊單位甲", "old", { remark: "改隸更為680402" }),
            record("r2", "610341", "舊單位乙", "old", { remark: "改隸更為680402" }),
            record("r3", "680402", "新單位", "new")
        ], 2027);
        expect(shared.records.every((item) => item.explicitMappingConflict)).toBe(true);
        expect(shared.rows.every((row) => !row.confirmed)).toBe(true);

        const resolved = analyzeRecords([
            missing.records[0],
            record("r2", "680402", "新單位", "new")
        ], 2027);
        expect(resolved.records.every((item) => !item.explicitMappingConflict)).toBe(true);
    });

    it("備註目標名稱只有近似而非完全相同時仍待人工確認", () => {
        const analysis = analyzeRecords([
            record("r1", "430104", "資訊應用一部數據工程科", "old", {
                parentCode: "430000",
                remark: "裁撤，改隸更為資訊與轉型治理部數據工程科"
            }),
            record("r2", "430401", "資訊轉型治理部數據工程科", "new", { parentCode: "430000" })
        ], 2027);

        expect(analysis.rows).toHaveLength(1);
        expect(analysis.rows[0].judgment).toBe("疑似對應");
        expect(analysis.rows[0].confirmed).toBe(false);
        expect(analysis.rows[0].reason).toContain("備註指定名稱");
    });

    it("只有裁撤資訊的舊單位維持無對應，不建立推測配對", () => {
        const analysis = analyzeRecords([
            record("r1", "610320", "已裁撤單位", "old", { remark: "裁撤" })
        ], 2027);

        expect(analysis.rows[0].judgment).toBe("無對應新單位");
        expect(analysis.rows[0].newRecord).toBeNull();
    });

    it("無對應判定指出缺少的新舊側，摘要仍正確統計", () => {
        const analysis = analyzeRecords([
            record("r1", "610320", "裁撤測試單位", "old"),
            record("r2", "680901", "新增測試組織", "new")
        ], 2027);
        const checks = runIntegrityChecks(analysis.records, analysis.rows, 2027);
        const summary = summarize(analysis.records, analysis.rows, checks);
        const mapping = exportWorkbook(XLSX, analysis.records, analysis.rows, checks, 2027)
            .workbook.Sheets["單位舊新對照"];

        expect(analysis.rows.find((row) => row.oldRecord)?.judgment).toBe("無對應新單位");
        expect(analysis.rows.find((row) => row.newRecord)?.judgment).toBe("無對應舊單位");
        expect(summary.oldUnmatched).toBe(1);
        expect(summary.newUnmatched).toBe(1);
        expect(mapping.E2.v).toBe("無對應新單位");
        expect(mapping.E3.v).toBe("無對應舊單位");
    });

    it("重複代號不會被自動配對或標為已確認", () => {
        const analysis = analyzeRecords([
            record("r1", "430105", "單位甲", "new"),
            record("r2", "430105", "單位乙", "new")
        ], 2027);

        expect(analysis.duplicateCodeGroups).toBe(1);
        expect(analysis.rows.every((row) => row.judgment === "資料衝突" && !row.confirmed)).toBe(true);
        expect(analysis.rows.every((row) => !row.oldRecord || !row.newRecord)).toBe(true);
    });

    it("人工修正重複代號後重新分析，仍保留每筆來源資料", () => {
        const records = [
            record("r1", "430105", "單位甲", "new"),
            record("r2", "430105", "單位乙", "new")
        ];
        const corrected = createEffectiveRecords(records, { r2: "430205" });
        const analysis = analyzeRecords(corrected, 2027);

        expect(analysis.records).toHaveLength(2);
        expect(analysis.duplicateCodeGroups).toBe(0);
        expect(new Set(analysis.records.map((item) => item.normalizedCode))).toEqual(new Set(["430105", "430205"]));
        expect(analysis.rows).toHaveLength(2);
    });

    it("來源資料從整理結果移除時完整性檢查 FAIL", () => {
        const analysis = analyzeRecords([record("r1", "610320", "舊單位", "old")], 2027);
        const checks = runIntegrityChecks(analysis.records, [], 2027);

        expect(checks.find((check) => check.id === "coverage").status).toBe("FAIL");
    });

    it("欄位順序改變時仍依表頭名稱找到代號、名稱與日期", () => {
        const mapping = detectColumnMapping(["備註", "啟用日", "單位名稱", "單位代碼", "裁撤日"]);

        expect(mapping).toMatchObject({ code: 3, name: 2, effectiveDate: 1, endDate: 4, remark: 0 });
    });

    it("同名多筆單位不會被直接合併", () => {
        const analysis = analyzeRecords([
            record("r1", "610100", "金融通路部", "old"),
            record("r2", "610200", "金融通路部", "old"),
            record("r3", "680300", "金融通路部", "new")
        ], 2027);

        expect(analysis.rows.some((row) => row.oldRecord && row.newRecord)).toBe(false);
        expect(analysis.rows.filter((row) => row.oldRecord).every((row) => row.conflict)).toBe(true);
    });

    it("相似名稱或相同上層欄位只提供待確認疑似配對", () => {
        const analysis = analyzeRecords([
            record("r1", "610300", "企業保險營業部", "old", { parentCode: "680000" }),
            record("r2", "680400", "企業保險營業一部", "new", { parentCode: "680000" })
        ], 2027);

        expect(analysis.rows).toHaveLength(1);
        expect(analysis.rows[0].judgment).toBe("疑似對應");
        expect(analysis.rows[0].confirmed).toBe(false);
        expect(analysis.rows[0].reason).toContain("上層單位欄位相同");
    });

    it("日期解析嚴格驗證，且有年度異動日期但不足以判定新舊時交由人工", () => {
        expect(parseDate("2027/1/1")).toEqual({ value: "2027-01-01", invalid: false });
        expect(parseDate("2027-02-30")).toEqual({ value: "", invalid: true });
        const analysis = analyzeRecords([
            record("r1", "610100", "既有單位", "review", {
                effectiveDate: "2024-01-01",
                endDate: "",
                changeDate: "2027-03-01"
            })
        ], 2027);

        expect(analysis.rows[0].judgment).toBe("待分類");
        expect(runIntegrityChecks(analysis.records, analysis.rows, 2027).find((check) => check.id === "processed").status).toBe("FAIL");
    });

    it("備註提及新增且裁撤日欄確實空白時只建議新單位側，仍要求人工覆核", () => {
        const analysis = analyzeRecords([
            record("r1", "990001", "新設測試單位", "review", { remark: "新增單位" })
        ], 2027);
        const row = analysis.rows[0];

        expect(row.suggestedRole).toBe("new");
        expect(analysis.rows).toHaveLength(1);
        expect(row.unclassifiedRecord.id).toBe("r1");
        expect(row.newRecord).toBeNull();
        expect(row.judgment).toBe("待分類");
        expect(row.confirmed).toBe(false);
        expect(row.reason).toContain("程式初步放在新單位欄");
        expect(runIntegrityChecks(analysis.records, analysis.rows, 2027)
            .find((check) => check.id === "processed").status).toBe("FAIL");
    });

    it("設定年度的啟用日優先提供新單位初判，並明確要求人工確認", () => {
        const analysis = analyzeRecords([
            record("r1", "990010", "依啟用日判斷單位", "review", {
                effectiveDate: "2027-01-01",
                endDate: "2026-12-31"
            })
        ], 2027);

        expect(analysis.rows[0].suggestedRole).toBe("new");
        expect(analysis.rows[0].unclassifiedRecord.id).toBe("r1");
        expect(analysis.rows[0].newRecord).toBeNull();
        expect(analysis.rows[0].reason).toContain("按照啟用日初步判斷為新單位");
        expect(analysis.rows[0].reason).toContain("日期衝突");
        expect(analysis.rows[0].confirmed).toBe(false);
    });

    it("更名備註的新單位沒有舊單位列時不捏造配對，提醒 SmartFlow 代號待確認", () => {
        const analysis = analyzeRecords([
            record("r1", "990011", "更名後單位", "new", { remark: "本單位更名" })
        ], 2027);
        const row = analysis.rows[0];

        expect(row.judgment).toBe("無對應舊單位");
        expect(row.oldRecord).toBeNull();
        expect(row.newRecord.id).toBe("r1");
        expect(row.renameWithoutSource).toBe(true);
        expect(row.reason).toContain("備註標示更名");
        expect(row.reason).toContain("SmartFlow 代號是否變更待確認");
        expect(row.confirmed).toBe(false);
    });

    it("未更名的否定備註不觸發更名提示", () => {
        const analysis = analyzeRecords([
            record("r1", "990012", "維持原名單位", "new", { remark: "未更名" })
        ], 2027);

        expect(analysis.rows[0].renameWithoutSource).toBe(false);
    });

    it("年度首日啟用及異動的新單位備註更名時提示可能復效，不猜測舊資料", () => {
        const analysis = analyzeRecords([
            record("r1", "990020", "測試單位", "new", { remark: "更名，原測試體系" })
        ], 2027);
        const row = analysis.rows[0];

        expect(row.newRecord.id).toBe("r1");
        expect(row.oldRecord).toBeNull();
        expect(row.confirmed).toBe(false);
        expect(withReactivationHint(row, 2027, "更名；舊代號待確認")).toBe("更名；舊單位復效(待確認)");

        const manualRow = { ...row, reason: "人工調整配對；請確認關係與備註是否一致。", touched: true };
        expect(withReactivationHint(manualRow, 2027, "")).toBe("更名；舊單位復效(待確認)");
        expect(withReactivationHint({ ...manualRow, newRecord: null }, 2027, "")).toBe("");
    });

    it("新單位即使有配對仍顯示可能復效；非首日異動或否定更名則不提示", () => {
        const analysis = analyzeRecords([
            record("r1", "990001", "舊測試單位", "old", { remark: "改為990002" }),
            record("r2", "990002", "新測試單位", "new", { remark: "更名" }),
            record("r3", "990003", "其他單位", "new", { remark: "未更名" }),
            record("r4", "990004", "其他新單位", "new", { remark: "更名", changeDate: "2027-02-01" })
        ], 2027);
        const matched = analysis.rows.find((row) => row.newRecord?.id === "r2");
        expect(matched.oldRecord.id).toBe("r1");
        expect(withReactivationHint(matched, 2027, "需確認／換碼")).toBe("需確認／換碼；舊單位復效(待確認)");
        expect(withReactivationHint(analysis.rows.find((row) => row.newRecord?.id === "r3"), 2027, "原判斷"))
            .toBe("原判斷");
        expect(withReactivationHint(analysis.rows.find((row) => row.newRecord?.id === "r4"), 2027, "原判斷"))
            .toBe("原判斷");
    });

    it("既有單位於年度內改隸且裁撤日空白時使用精簡覆核說明", () => {
        const analysis = analyzeRecords([
            record("r1", "260200", "財務部", "review", {
                changeDate: "2027-01-01",
                effectiveDate: "2024-02-05",
                endDate: "",
                endDateFieldPresent: true,
                remark: "改隸<財務群>，原財務投資暨企劃群"
            })
        ], 2027);
        const row = analysis.rows[0];

        expect(row.suggestedRole).toBe("old");
        expect(row.judgment).toBe("待分類");
        expect(row.reason).toBe("既有單位改隸；代號暫維持，請確認 SmartFlow 隸屬／簽核設定。");
        expect(row.confirmed).toBe(false);
    });

    it("既有單位於年度內更名且裁撤日空白時先列舊側並提醒代號維持", () => {
        const analysis = analyzeRecords([
            record("r1", "260000", "財務群", "review", {
                changeDate: "2027-01-01",
                effectiveDate: "2024-09-01",
                endDate: "",
                endDateFieldPresent: true,
                remark: "更名，原財務投資暨企劃群"
            })
        ], 2027);
        const row = analysis.rows[0];

        expect(row.suggestedRole).toBe("old");
        expect(row.judgment).toBe("待分類");
        expect(row.reason).toBe("既有單位更名；代號暫維持，請確認 SmartFlow 隸屬／簽核設定。");
        expect(row.confirmed).toBe(false);
    });

    it("不符合新增線索、裁撤欄缺失或新增語意否定時只建議舊單位側", () => {
        const analysis = analyzeRecords([
            record("r1", "990001", "一般待分類單位", "review", { remark: "組織調整" }),
            record("r2", "990002", "欄位缺失單位", "review", {
                remark: "新增單位",
                endDateFieldPresent: false
            }),
            record("r3", "990003", "否定新增單位", "review", { remark: "取消新增" })
        ], 2027);

        expect(analysis.rows.map((row) => row.suggestedRole)).toEqual(["old", "old", "old"]);
        expect(analysis.rows.every((row) => row.judgment === "待分類" && !row.confirmed)).toBe(true);
    });

    it("多個舊單位指向同一新單位時只警告，不強制一對一", () => {
        const analysis = analyzeRecords([
            record("r1", "610101", "舊甲", "old", { remark: "改為680402" }),
            record("r2", "610102", "舊乙", "old", { remark: "改為680402" }),
            record("r3", "680402", "新單位", "new")
        ], 2027);

        const checks = runIntegrityChecks(analysis.records, analysis.rows, 2027);
        expect(checks.find((check) => check.id === "many-to-one").status).toBe("WARNING");
    });
});

describe("Excel 解析與匯出", () => {
    it("依欄名讀取不同工作表與日期，展開合併代號，並略過公式", async () => {
        const worksheet = XLSX.utils.aoa_to_sheet([
            ["年度異動"],
            ["啟用日", "單位名稱", "異動日期", "單位代碼", "裁撤日", "備註"],
            ["2027/1/1", "新單位甲", "2027-01-01", "430105", "", ""],
            [new Date("2027-01-01T00:00:00.000Z"), "新單位乙", "2027-01-01", "", "", ""]
        ]);
        worksheet["!merges"] = [XLSX.utils.decode_range("D3:D4")];
        worksheet.F3 = { t: "n", f: "1+1", v: 2 };
        worksheet.E4 = { t: "e", v: 0 };
        worksheet["!ref"] = "A1:F4";
        const workbook = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(workbook, worksheet, "年度異動清單");
        const file = makeFile(XLSX.write(workbook, { type: "array", bookType: "xlsx" }));

        const inspected = await inspectWorkbook(file, XLSX);
        const profile = inspected.sheets[0];
        const records = readSheetRecords(profile, profile.mapping, file.name, XLSX);

        expect(profile.name).toBe("年度異動清單");
        expect(profile.headerRowNumber).toBe(2);
        expect(profile.mapping).toMatchObject({ code: 3, name: 1, effectiveDate: 0, changeDate: 2, endDate: 4 });
        expect(records).toHaveLength(2);
        expect(records[1].originalCode).toBe("430105");
        expect(records[1].sourceRow).toBe(4);
        expect(records[1].effectiveDate).toBe("2027-01-01");
        expect(records[0].remark).toBe("");
        expect(records[0].parseWarnings.some((warning) => warning.includes("公式未執行"))).toBe(true);
        expect(records[1].endDate).toBe("");
        expect(records[1].parseWarnings.some((warning) => warning.includes("Excel 錯誤值"))).toBe(true);
    });

    it("允許手動指定自動偵測範圍以外的表頭列", async () => {
        const rows = Array.from({ length: 30 }, (_, index) => [`標題 ${index + 1}`]);
        rows.push(["單位代碼", "單位名稱", "啟用日"]);
        rows.push(["430105", "新單位", "2027/1/1"]);
        const worksheet = XLSX.utils.aoa_to_sheet(rows);
        const workbook = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(workbook, worksheet, "LongHeader");
        const file = makeFile(XLSX.write(workbook, { type: "array", bookType: "xlsx" }));

        const profile = (await inspectWorkbook(file, XLSX)).sheets[0];
        const headers = readHeaderRow(profile, 31, XLSX);
        profile.headerRowNumber = 31;
        profile.headers = headers;
        profile.mapping = detectColumnMapping(headers);
        const records = readSheetRecords(profile, profile.mapping, file.name, XLSX);

        expect(records).toHaveLength(1);
        expect(records[0].sourceRow).toBe(32);
        expect(records[0].originalCode).toBe("430105");
    });

    it("匯出恆為兩個美化工作表、包含檢查公式且不把文字當成公式", async () => {
        const source = record("r1", "610320", "舊單位", "old", { remark: "=HYPERLINK(\"https://example.invalid\")" });
        const analysis = analyzeRecords([source], 2027);
        const checks = runIntegrityChecks(analysis.records, analysis.rows, 2027);
        const { workbook, stylePlan } = exportWorkbook(XLSX, analysis.records, analysis.rows, checks, 2027);
        const mapping = workbook.Sheets["單位舊新對照"];
        const testing = workbook.Sheets["Excel測試"];

        expect(workbook.SheetNames).toEqual(["單位舊新對照", "Excel測試"]);
        expect(mapping.I2.v).toBe("'=HYPERLINK(\"https://example.invalid\")");
        expect(mapping.I2.f).toBeUndefined();
        expect(testing.F14.f).toContain("COUNTIF");
        expect(testing.A5.v).toBe("測試報告");
        expect(["A6", "A7", "A8", "A9", "A10"].map((cell) => testing[cell].v))
            .toEqual(["資料完整性", "代號唯一性", "明確配對衝突", "人工待確認", "業務分類完成度"]);
        expect(testing.C8.v).toContain("不保證所有配對正確");
        expect(summarize(analysis.records, analysis.rows, checks).sourceRows).toBe(1);
        const outputBytes = await writeStyledWorkbook(XLSX, workbook, stylePlan);
        expectZipEntriesToBeFullyIndexed(outputBytes);
        const output = XLSX.read(outputBytes, {
            type: "array",
            cellFormula: true,
            cellStyles: true
        });
        expect(output.SheetNames).toEqual(["單位舊新對照", "Excel測試"]);
        expect(output.Sheets["Excel測試"].F14.f).toContain("COUNTIF");
        expect(output.Sheets["單位舊新對照"].A1.s.fgColor.rgb).toBe("17365D");
        expect(output.Sheets["單位舊新對照"].I2.s.fgColor.rgb).toBe("FBE8E8");
        expect(stylePlan.sheets[0].freezePane).toEqual({ xSplit: 2, ySplit: 1 });
        expect(output.Sheets["單位舊新對照"]["!cols"][1].wch).toBe(43);
        const sheetXml = workbookXmlEntry(outputBytes, "xl/worksheets/sheet2.xml");
        const stylesXml = workbookXmlEntry(outputBytes, "xl/styles.xml");
        const bookXml = workbookXmlEntry(outputBytes, "xl/workbook.xml");
        expect(sheetXml).toContain('<conditionalFormatting sqref="B6:B10">');
        expect(sheetXml).toContain('<conditionalFormatting sqref="I14:I14">');
        expect(sheetXml.indexOf("<mergeCells")).toBeGreaterThan(-1);
        expect(sheetXml.indexOf("<ignoredErrors")).toBeGreaterThan(-1);
        expect(sheetXml.indexOf("<mergeCells")).toBeLessThan(sheetXml.indexOf("<conditionalFormatting"));
        expect(sheetXml.lastIndexOf("</conditionalFormatting>")).toBeLessThan(sheetXml.indexOf("<ignoredErrors"));
        expect(sheetXml).toContain('LEFT(B6,7)="WARNING"');
        expect(sheetXml).toContain('I14="FAIL"');
        expect(stylesXml).toContain('<dxfs count="3">');
        const differentialStyles = [...stylesXml.matchAll(/<dxf>([\s\S]*?)<\/dxf>/g)].map((match) => match[1]);
        expect(differentialStyles).toEqual([
            '<fill><patternFill><bgColor rgb="FFE1F2E6"/></patternFill></fill>',
            '<fill><patternFill><bgColor rgb="FFFBE8E8"/></patternFill></fill>',
            '<fill><patternFill><bgColor rgb="FFFFF0CC"/></patternFill></fill>'
        ]);
        for (const cell of ["B6", "I14"]) {
            expect(sheetXml).toContain(`dxfId="0" priority="${cell === "B6" ? 1 : 4}"><formula>OR(${cell}="PASS",`);
            expect(sheetXml).toContain(`dxfId="1" priority="${cell === "B6" ? 2 : 5}"><formula>${cell}="FAIL"`);
            expect(sheetXml).toContain(`dxfId="2" priority="${cell === "B6" ? 3 : 6}"><formula>OR(LEFT(${cell},7)="WARNING"`);
        }
        expect(bookXml).toContain('<calcPr calcMode="auto" fullCalcOnLoad="1" forceFullCalc="1"/>');
    });

    it("匯出待分類單位時，代號名稱來源顯示在對照表可見欄位", async () => {
        const source = record("r1", "999100", "待分類測試單位", "review");
        const analysis = analyzeRecords([source], 2027);
        const checks = runIntegrityChecks(analysis.records, analysis.rows, 2027);
        const result = exportWorkbook(XLSX, analysis.records, analysis.rows, checks, 2027);
        const bytes = await writeStyledWorkbook(XLSX, result.workbook, result.stylePlan);
        const output = XLSX.read(bytes, { type: "array", cellStyles: true });
        const mapping = output.Sheets["單位舊新對照"];

        expect(mapping.J1.v).toBe("未分類來源");
        expect(mapping.J2.v).toContain("Changes!2");
        expect(mapping.A2.v).toBe("999100");
        expect(mapping.B2.v).toBe("待分類測試單位");
        expect(mapping.E2.v).toBe("待分類");
        expect(mapping.G2.v).toContain("程式初步放在舊單位欄");
        expect(mapping["!cols"][9].hidden).not.toBe(true);
        expect(mapping["!autofilter"].ref).toBe("A1:L2");
    });

    it("新增線索的待分類來源放在新單位欄，測試工作表仍列為待分類", () => {
        const source = record("r1", "999101", "新設測試單位", "review", {
            remark: "新增單位",
            endDate: "",
            endDateFieldPresent: true
        });
        const analysis = analyzeRecords([source], 2027);
        const checks = runIntegrityChecks(analysis.records, analysis.rows, 2027);
        const result = exportWorkbook(XLSX, analysis.records, analysis.rows, checks, 2027);
        const mapping = result.workbook.Sheets["單位舊新對照"];
        const test = result.workbook.Sheets["Excel測試"];

        expect(mapping.C2.v).toBe("999101");
        expect(mapping.D2.v).toBe("新設測試單位");
        expect(mapping.A2.v).toBe("");
        expect(mapping.E2.v).toBe("待分類");
        expect(mapping.G2.v).toContain("需人工覆核");
        expect(mapping.J2.v).toContain("Changes!2");
        expect(test.K14.v).toBe("review");
        expect(checks.find((check) => check.id === "processed").status).toBe("FAIL");
    });

    it("更名但缺少舊單位的匯出標示代號待確認", async () => {
        const source = record("r1", "990011", "更名後單位", "new", { remark: "本單位更名" });
        const analysis = analyzeRecords([source], 2027);
        const result = exportWorkbook(
            XLSX,
            analysis.records,
            analysis.rows,
            runIntegrityChecks(analysis.records, analysis.rows, 2027),
            2027
        );
        const mapping = result.workbook.Sheets["單位舊新對照"];

        expect(mapping.F2.v).toBe("更名；舊單位復效(待確認)");
        expect(mapping.G2.v).toContain("SmartFlow 代號是否變更待確認");
        expect(mapping.G2.v).not.toContain("可能為停用單位復效");
        expect(mapping.A2.v).toBe("");
        expect(mapping.C2.v).toBe("990011");
        const bytes = await writeStyledWorkbook(XLSX, result.workbook, result.stylePlan);
        const output = XLSX.read(bytes, { type: "array" });
        expect(output.Sheets["單位舊新對照"].F2.v).toBe("更名；舊單位復效(待確認)");
        expect(output.Sheets["單位舊新對照"].G2.v).not.toContain("可能為停用單位復效");
    });

    it("一對一配對的 Excel 關係公式不會因計入自身而產生 WARNING", () => {
        const analysis = analyzeRecords([
            record("r1", "610340", "舊單位", "old", { remark: "改隸更為680402" }),
            record("r2", "680402", "新單位", "new")
        ], 2027);
        const checks = runIntegrityChecks(analysis.records, analysis.rows, 2027);
        const result = exportWorkbook(XLSX, analysis.records, analysis.rows, checks, 2027);
        const mapping = result.workbook.Sheets["單位舊新對照"];
        const test = result.workbook.Sheets["Excel測試"];

        expect(checks.find((check) => check.id === "many-to-one").status).toBe("PASS");
        expect(checks.find((check) => check.id === "one-to-many").status).toBe("PASS");
        expect(mapping.P2.f).toContain(">1");
        expect(mapping.Q2.f).toContain(">1");
        expect(test.C9.f).toContain("SUM('單位舊新對照'!$P$2:$P$");
        expect(test.C9.f).toContain("SUM('單位舊新對照'!$Q$2:$Q$");
    });

    it("報告涵蓋缺漏、解析警告、重複、待分類與每列待確認計數", () => {
        const analysis = analyzeRecords([
            record("r1", "430105", "單位甲", "new", { parseWarnings: ["日期無法解析"] }),
            record("r2", "430105", "單位乙", "new"),
            record("r3", "990000", "待分類單位", "review")
        ], 2027);
        const rows = analysis.rows.filter((row) => row.newRecord?.id !== "r2");
        const conflictRow = rows.find((row) => row.newRecord?.id === "r1");
        expect(conflictRow.conflict).toBe(true);
        expect(conflictRow.confirmed).toBe(false);
        const { workbook } = exportWorkbook(XLSX, analysis.records, rows, [], 2027);
        const mapping = workbook.Sheets["單位舊新對照"];
        const test = workbook.Sheets["Excel測試"];

        expect(mapping.R2.v).toBe("否");
        expect(mapping.S2.v).toBe("是");
        expect(test.B9.f).toContain('SUMPRODUCT(--(');
        expect(test.B9.f).toContain(`('單位舊新對照'!$R$2:$R$3="否")+('單位舊新對照'!$S$2:$S$3="是")>0`);
        expect(test.F15.f).toContain("'單位舊新對照'!$M:$O");
        expect([mapping.M2.v, mapping.N2.v, mapping.O2.v, mapping.M3.v, mapping.N3.v, mapping.O3.v])
            .not.toContain(test.J15.v);
        expect(test.B6.f).toContain('COUNTIF(I14:I16,"FAIL")');
        expect(test.I14.f).toContain('M14="是"');
        expect(test.M14.v).toBe("是");
        expect(test.G14.f).toContain('COUNTIF($E$14:$E$16,E14)>1');
        expect(test.E14.v).toBe(test.E15.v);
        expect(test.K16.v).toBe("review");
        expect(test.B10.f).toContain('COUNTIF(H14:H16,"是")=3');
        expect(test.H16.f).toContain('K16="old"');
        expect(test.C10.f).toContain(" / 3 筆來源列");
    });

    it("明確指定衝突與新舊備註矛盾獨立匯出，未涵蓋來源仍保留衝突標記", () => {
        const missing = analyzeRecords([
            record("r1", "610340", "舊單位", "old", { remark: "改隸更為680402" })
        ], 2027);
        const missingTest = exportWorkbook(XLSX, missing.records, [], [], 2027).workbook.Sheets["Excel測試"];
        expect(missingTest.N14.v).toBe("是");
        expect(missingTest.B8.f).toContain('COUNTIF(N14:N14,"是")>0');

        const contradictory = analyzeRecords([
            record("r1", "610340", "舊單位", "old", { remark: "裁撤，改隸更為680402" }),
            record("r2", "680402", "新單位", "new", { remark: "未裁撤" })
        ], 2027);
        const result = exportWorkbook(XLSX, contradictory.records, contradictory.rows, [], 2027);
        expect(result.workbook.Sheets["單位舊新對照"].T2.v).toBe("是");
        expect(result.workbook.Sheets["Excel測試"].B8.f).toContain("'單位舊新對照'!$T$2:$T$2");
    });

    it("人工選擇不同於明確指定的新單位時保留衝突", () => {
        const analysis = analyzeRecords([
            record("r1", "610340", "舊單位", "old", { remark: "改隸更為680402" }),
            record("r2", "680402", "指定新單位", "new"),
            record("r3", "680403", "其他新單位", "new")
        ], 2027);
        const [oldRecord, target, other] = analysis.records;
        expect(pairHasConflict(oldRecord, target, analysis.records)).toBe(false);
        expect(pairHasConflict(oldRecord, other, analysis.records)).toBe(true);
        const wrongRow = { ...analysis.rows[0], newRecord: other, conflict: false, confirmed: true };
        const result = exportWorkbook(XLSX, analysis.records, [wrongRow], [], 2027);
        const mapping = result.workbook.Sheets["單位舊新對照"];
        expect(mapping.S2.v).toBe("是");
        expect(mapping.T2.v).toBe("是");
    });

    it("待分類資料缺欄或有公式時明確標示，不輸出成無說明的空白列", async () => {
        const source = record("r1", "", "", "review", {
            parseWarnings: ["單位代號儲存格是公式；公式未執行且不採用快取值。"]
        });
        const analysis = analyzeRecords([source], 2027);
        const checks = runIntegrityChecks(analysis.records, analysis.rows, 2027);
        const result = exportWorkbook(XLSX, analysis.records, analysis.rows, checks, 2027);
        const mapping = result.workbook.Sheets["單位舊新對照"];

        expect(mapping.G2.v).toContain("公式未執行");
        expect(mapping.A2.v).toBe("（無代號）");
        expect(mapping.B2.v).toBe("（無名稱）");
        expect(mapping.J2.v).toContain("Changes!2");
    });

    it("套用範例配色：舊單位紅色、新單位藍色、SmartFlow列綠色且置底", async () => {
        const records = [
            record("r1", "610320", "獨立舊部門", "old"),
            record("r2", "680901", "獨立新部門", "new"),
            record("r3", "260201", "舊服務中心", "old"),
            record("r4", "260201A", "新服務中心", "new"),
            record("r5", "610900", "待分類單位", "review")
        ];
        const analysis = analyzeRecords(records, 2027);
        const checks = runIntegrityChecks(analysis.records, analysis.rows, 2027);
        const result = exportWorkbook(XLSX, analysis.records, analysis.rows, checks, 2027);
        const bytes = await writeStyledWorkbook(XLSX, result.workbook, result.stylePlan);
        const output = XLSX.read(bytes, { type: "array", cellStyles: true });
        const sheet = output.Sheets["單位舊新對照"];

        expect(sheet.A2.s.fgColor.rgb).toBe("FBE8E8");
        expect(sheet.A3.s.fgColor.rgb).toBe("E6F3FF");
        expect(sheet.A4.s.fgColor.rgb).toBe("FFF0CC");
        expect(sheet.A5.s.fgColor.rgb).toBe("E1F2E6");
    });
});

const samplePath = fileURLToPath(new URL("../temp/2027-單位異動.xlsx", import.meta.url));
it.skipIf(!existsSync(samplePath))("本機真實 Excel 回歸：欄位、來源列及重複代號可被辨識", async () => {
    const bytes = readFileSync(samplePath);
    const file = makeFile(bytes, "2027-單位異動.xlsx");
    const inspected = await inspectWorkbook(file, XLSX);
    const profile = inspected.sheets[0];
    const records = readSheetRecords(profile, profile.mapping, file.name, XLSX);
    const analysis = analyzeRecords(records, 2027);

    expect(profile.headerRowNumber).toBe(1);
    expect(profile.mapping).toMatchObject({ code: 0, name: 1, changeDate: 4, effectiveDate: 5, endDate: 6, remark: 15 });
    expect(records).toHaveLength(94);
    expect(records.every((item) => item.sourceSheet === "Sheet1" && item.sourceRow > 1)).toBe(true);
    expect(analysis.duplicateCodeGroups).toBeGreaterThan(0);
    const result = exportWorkbook(XLSX, analysis.records, analysis.rows, [], 2027);
    const output = await writeStyledWorkbook(XLSX, result.workbook, result.stylePlan);
    const sheetXml = workbookXmlEntry(output, "xl/worksheets/sheet2.xml");
    expect(sheetXml.indexOf("<ignoredErrors")).toBeGreaterThan(-1);
    expect(sheetXml.lastIndexOf("</conditionalFormatting>")).toBeLessThan(sheetXml.indexOf("<ignoredErrors"));
});
