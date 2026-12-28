import {
    FIELD_DEFINITIONS,
    analyzeRecords,
    createEffectiveRecords,
    detectColumnMapping,
    pairHasConflict,
    recordRole,
    runIntegrityChecks,
    sortComparisonRows,
    summarize,
    withReactivationHint
} from "./core.js";
import { exportWorkbook, inspectWorkbook, readHeaderRow, readSheetRecords, writeStyledWorkbook } from "./excel.js";

const state = {
    file: null,
    profiles: [],
    rawRecords: [],
    effectiveRecords: [],
    rows: [],
    roleOverrides: {},
    codeOverrides: {},
    checks: [],
    year: 2027,
    nextManualId: 1
};

const elements = {
    fileInput: document.getElementById("fileInput"),
    dropZone: document.getElementById("dropZone"),
    changeYear: document.getElementById("changeYear"),
    fileInfo: document.getElementById("fileInfo"),
    statusMessage: document.getElementById("statusMessage"),
    mappingPanel: document.getElementById("mappingPanel"),
    sheetProfiles: document.getElementById("sheetProfiles"),
    analyzeButton: document.getElementById("analyzeButton"),
    resultsPanel: document.getElementById("resultsPanel"),
    summaryCards: document.getElementById("summaryCards"),
    overallStatus: document.getElementById("overallStatus"),
    checkList: document.getElementById("checkList"),
    sourceCount: document.getElementById("sourceCount"),
    sourceTableBody: document.getElementById("sourceTableBody"),
    comparisonTableBody: document.getElementById("comparisonTableBody"),
    searchInput: document.getElementById("searchInput"),
    judgmentFilter: document.getElementById("judgmentFilter"),
    sortSelect: document.getElementById("sortSelect"),
    visibleRowCount: document.getElementById("visibleRowCount"),
    addRowButton: document.getElementById("addRowButton"),
    exportButton: document.getElementById("exportButton")
};

const labels = {
    old: "舊單位",
    new: "新單位",
    review: "待分類"
};

function showStatus(message, type = "") {
    elements.statusMessage.textContent = message;
    elements.statusMessage.className = `status-message ${type}`.trim();
}

function node(tag, className = "", text = "") {
    const element = document.createElement(tag);
    if (className) element.className = className;
    if (text !== "") element.textContent = text;
    return element;
}

function columnName(index) {
    let value = index + 1;
    let result = "";
    while (value > 0) {
        const remainder = (value - 1) % 26;
        result = String.fromCharCode(65 + remainder) + result;
        value = Math.floor((value - 1) / 26);
    }
    return result;
}

function selectedHeaderRow(profile) {
    return { rowNumber: profile.headerRowNumber, headers: profile.headers, mapping: profile.mapping };
}

function renderSheetProfiles() {
    elements.sheetProfiles.replaceChildren();
    for (const profile of state.profiles) {
        const card = node("article", `sheet-card${profile.error ? " error" : ""}`);
        const header = node("div", "sheet-card-header");
        const title = node("label", "sheet-title");
        const include = node("input");
        include.type = "checkbox";
        include.checked = profile.include;
        include.dataset.action = "include";
        include.dataset.sheet = profile.name;
        title.append(include, node("span", "", `工作表：${profile.name}`));
        header.append(title);
        if (profile.error) {
            card.append(header, node("p", "muted", profile.error));
            elements.sheetProfiles.append(card);
            continue;
        }

        const headerLabel = node("label", "sheet-header-select");
        headerLabel.append(node("span", "", "表頭列"));
        const headerSelect = node("input");
        headerSelect.type = "number";
        headerSelect.min = String(profile.range.s.r + 1);
        headerSelect.max = String(profile.range.e.r + 1);
        headerSelect.dataset.action = "header";
        headerSelect.dataset.sheet = profile.name;
        headerSelect.value = String(profile.headerRowNumber);
        headerLabel.append(headerSelect);
        header.append(headerLabel);
        card.append(header);

        const headers = selectedHeaderRow(profile)?.headers ?? [];
        const grid = node("div", "field-grid");
        for (const field of FIELD_DEFINITIONS) {
            const label = node("label", "field-map");
            label.append(node("span", "", field.label));
            const select = node("select");
            select.dataset.action = "mapping";
            select.dataset.sheet = profile.name;
            select.dataset.field = field.key;
            const empty = node("option", "", "（未指定）");
            empty.value = "";
            select.append(empty);
            headers.forEach((value, index) => {
                const option = node("option");
                option.value = String(index);
                option.textContent = `${columnName(index)} · ${value || "（空白欄）"}`;
                option.selected = profile.mapping[field.key] === index;
                select.append(option);
            });
            label.append(select);
            grid.append(label);
        }
        card.append(grid);
        elements.sheetProfiles.append(card);
    }
}

function updateProfileFromControl(event) {
    const control = event.target;
    const profile = state.profiles.find((item) => item.name === control.dataset.sheet);
    if (!profile) return;
    if (control.dataset.action === "include") {
        profile.include = control.checked;
    } else if (control.dataset.action === "header") {
        const rowNumber = Number(control.value);
        try {
            profile.headers = readHeaderRow(profile, rowNumber, window.XLSX);
            profile.headerRowNumber = rowNumber;
            profile.mapping = detectColumnMapping(profile.headers);
        } catch (error) {
            showStatus(error instanceof Error ? error.message : "表頭列號無效。", "error");
            renderSheetProfiles();
            return;
        }
        renderSheetProfiles();
    } else if (control.dataset.action === "mapping") {
        profile.mapping[control.dataset.field] = control.value === "" ? null : Number(control.value);
    }
}

function clearCurrentSession() {
    state.rawRecords = [];
    state.effectiveRecords = [];
    state.rows = [];
    state.roleOverrides = {};
    state.codeOverrides = {};
    state.checks = [];
    state.profiles = [];
    elements.resultsPanel.hidden = true;
    elements.mappingPanel.hidden = true;
    elements.fileInfo.hidden = true;
}

async function loadFile(file) {
    clearCurrentSession();
    state.file = file;
    if (!file) return;
    try {
        const inspected = await inspectWorkbook(file, window.XLSX);
        state.profiles = inspected.sheets;
        elements.fileInfo.textContent = `${file.name} · ${(file.size / 1024).toFixed(1)} KB · ${state.profiles.length} 個可見工作表`;
        elements.fileInfo.hidden = false;
        elements.mappingPanel.hidden = false;
        renderSheetProfiles();
        showStatus("已在本機讀取工作表結構。請檢查欄位辨識並選擇要分析的工作表。", "success");
    } catch (error) {
        state.file = null;
        showStatus(error instanceof Error ? error.message : "無法解析此 Excel 檔案。", "error");
    }
}

function validateProfile(profile) {
    const issues = [];
    for (const key of ["code", "name"]) {
        if (!Number.isInteger(profile.mapping[key])) {
            const field = FIELD_DEFINITIONS.find((item) => item.key === key);
            issues.push(`${profile.name}：請選擇「${field.label}」欄位。`);
        }
    }
    const selected = Object.entries(profile.mapping).filter(([, index]) => Number.isInteger(index));
    if (selected.some(([key, index]) => selected.some(([otherKey, otherIndex]) => key !== otherKey && index === otherIndex))) {
        issues.push(`${profile.name}：不同欄位不可重複使用同一欄。`);
    }
    return issues;
}

function effectiveRecords() {
    return createEffectiveRecords(state.rawRecords, state.codeOverrides);
}

function recordConflict(record, analysis) {
    return recordHasConflictForAnalysis(record, analysis);
}

function recordHasConflictForAnalysis(record, analysis) {
    return !record.normalizedCode ||
        !record.unitName ||
        Boolean(record.parseWarnings?.length) ||
        analysis.duplicateCodes.some(([, group]) => group.some((item) => item.id === record.id));
}

function makeStandaloneRow(record, analysis) {
    const role = recordRole(record, state.year, state.roleOverrides[record.id]);
    const conflict = recordConflict(record, analysis);
    if (role === "old") {
        return {
            id: `row-manual-${state.nextManualId++}`,
            oldRecord: record,
            newRecord: null,
            unclassifiedRecord: null,
            judgment: conflict ? "資料衝突" : "舊單位無對應",
            reason: "此來源列未與其他單位建立對應。",
            confidence: "",
            smartFlowUnchanged: false,
            conflict,
            confirmed: false,
            touched: false
        };
    }
    if (role === "new") {
        return {
            id: `row-manual-${state.nextManualId++}`,
            oldRecord: null,
            newRecord: record,
            unclassifiedRecord: null,
            judgment: conflict ? "資料衝突" : "新單位無對應",
            reason: "此來源列未與其他單位建立對應。",
            confidence: "",
            smartFlowUnchanged: false,
            conflict,
            confirmed: false,
            touched: false
        };
    }
    return {
        id: `row-manual-${state.nextManualId++}`,
        oldRecord: null,
        newRecord: null,
        unclassifiedRecord: record,
        suggestedRole: analysis.rows.find((row) => row.unclassifiedRecord?.id === record.id)?.suggestedRole,
        judgment: "待分類",
        reason: "日期條件不足以判斷新舊，請人工分類。",
        confidence: "",
        smartFlowUnchanged: false,
        conflict,
        confirmed: false,
        touched: false
    };
}

function refreshTouchedRow(row, recordMap, analysis) {
    row.oldRecord = row.oldRecord ? recordMap.get(row.oldRecord.id) ?? null : null;
    row.newRecord = row.newRecord ? recordMap.get(row.newRecord.id) ?? null : null;
    row.unclassifiedRecord = row.unclassifiedRecord ? recordMap.get(row.unclassifiedRecord.id) ?? null : null;
    const hasMissingField = [row.oldRecord, row.newRecord, row.unclassifiedRecord]
        .filter(Boolean)
        .some((record) => recordHasConflictForAnalysis(record, analysis)) ||
        Boolean(row.oldRecord && row.newRecord && pairHasConflict(row.oldRecord, row.newRecord, analysis.records));
    row.smartFlowUnchanged = Boolean(
        row.oldRecord?.normalizedCode &&
        row.newRecord?.normalizedCode &&
        row.oldRecord.normalizedCode.slice(0, 6) === row.newRecord.normalizedCode.slice(0, 6)
    );
    if (hasMissingField) {
        row.conflict = true;
        row.confirmed = false;
        row.judgment = "資料衝突";
    } else if (row.judgment === "資料衝突") {
        row.conflict = false;
        row.confirmed = false;
        row.judgment = row.oldRecord && row.newRecord
            ? "人工待確認"
            : row.oldRecord ? "舊單位無對應" : row.newRecord ? "新單位無對應" : "待分類";
    } else {
        row.conflict = false;
    }
    return row;
}

function rebuildRows(resetIds = []) {
    const records = effectiveRecords();
    const analysis = analyzeRecords(records, state.year, state.roleOverrides);
    const recordMap = new Map(analysis.records.map((record) => [record.id, record]));
    const reset = new Set(resetIds);
    const touchedRows = state.rows.filter((row) =>
        row.touched && !rowRecords(row).some((record) => reset.has(record.id))
    )
        .map((row) => refreshTouchedRow({ ...row }, recordMap, analysis));
    const touchedIds = new Set(touchedRows.flatMap(rowRecords).map((record) => record.id));
    const freshRows = analysis.rows.filter((row) => !rowRecords(row).some((record) => touchedIds.has(record.id)));
    state.effectiveRecords = analysis.records;
    state.rows = [...touchedRows, ...freshRows];
    const represented = new Set(state.rows.flatMap(rowRecords).map((record) => record.id));
    for (const record of state.effectiveRecords) {
        if (!represented.has(record.id)) state.rows.push(makeStandaloneRow(record, analysis));
    }
    updateResults();
}

function rowRecords(row) {
    return [row.oldRecord, row.newRecord, row.unclassifiedRecord].filter(Boolean);
}

function updateResults() {
    state.checks = runIntegrityChecks(state.effectiveRecords, state.rows, state.year, state.roleOverrides);
    const summary = summarize(state.effectiveRecords, state.rows, state.checks);
    renderSummary(summary);
    renderChecks();
    renderSourceRows();
    renderJudgmentFilter();
    renderComparisonRows();
    elements.resultsPanel.hidden = false;
    elements.exportButton.disabled = state.effectiveRecords.length === 0;
}

function renderSummary(summary) {
    const cards = [
        ["原始資料筆數", summary.sourceRows],
        ["不重複單位代號", summary.uniqueCodes],
        ["明確對應", summary.explicit],
        ["疑似對應", summary.suspicious],
        ["舊單位無對應", summary.oldUnmatched],
        ["新單位無對應", summary.newUnmatched],
        ["SmartFlow 免換碼", summary.smartFlow],
        ["重複代號組數", summary.duplicateCodeGroups]
    ];
    elements.summaryCards.replaceChildren(...cards.map(([label, value], index) => {
        const card = node("div", `summary-card${index === 7 && value ? " alert" : index === 6 && value ? " success" : ""}`);
        card.append(node("span", "summary-label", label), node("strong", "", String(value)));
        return card;
    }));
    elements.overallStatus.className = `status-pill ${summary.status}`;
    elements.overallStatus.textContent = summary.status;
}

function renderChecks() {
    elements.checkList.replaceChildren(...state.checks.map((check) => {
        const item = node("div", "check-item");
        item.append(
            node("span", `check-mark ${check.status}`, check.status),
            node("div", "", "")
        );
        const copy = item.lastElementChild;
        copy.append(node("strong", "", check.label), node("p", "", check.detail));
        return item;
    }));
}

function roleValue(record) {
    return state.roleOverrides[record.id] ?? "auto";
}

function renderSourceRows() {
    elements.sourceCount.textContent = `${state.effectiveRecords.length} 筆來源列`;
    const rows = state.effectiveRecords.map((record) => {
        const tr = node("tr");
        const source = node("td");
        source.append(
            node("strong", "", `${record.sourceSheet}!${record.sourceRow}`),
            node("small", "source-ref", record.sourceFile)
        );
        const originalCode = node("td", "code-cell", record.originalCode || "（空白）");
        const correctionCell = node("td");
        const correction = node("input", "source-code-input");
        correction.type = "text";
        correction.value = Object.hasOwn(state.codeOverrides, record.id) ? state.codeOverrides[record.id] : record.originalCode;
        correction.setAttribute("aria-label", `${record.sourceSheet} 第 ${record.sourceRow} 列本次使用代號`);
        correction.dataset.action = "code";
        correction.dataset.record = record.id;
        correctionCell.append(correction);
        const unit = node("td", "source-unit");
        unit.append(node("strong", "", record.unitName || "（缺少單位名稱）"));
        if (record.parseWarnings?.length) unit.append(node("small", "source-ref", record.parseWarnings.join("；")));
        const roleCell = node("td");
        const role = node("select", "role-select");
        role.dataset.action = "role";
        role.dataset.record = record.id;
        for (const [value, label] of [["auto", `自動：${labels[record.role] ?? labels.review}`], ["old", "舊單位"], ["new", "新單位"], ["review", "待分類"]]) {
            const option = node("option", "", label);
            option.value = value;
            option.selected = roleValue(record) === value;
            role.append(option);
        }
        roleCell.append(role);
        const detailsCell = node("td");
        const details = node("details");
        const summary = node("summary", "details-summary", `檢視 ${record.sourceFields?.length ?? 0} 欄`);
        const detailList = node("div", "source-details");
        for (const item of record.sourceFields ?? []) {
            const line = node("div", "source-detail-item");
            line.append(
                node("span", "", item.header),
                node("span", "", item.formula ? "（公式未執行）" : item.value || "（空白）")
            );
            detailList.append(line);
        }
        details.append(summary, detailList);
        detailsCell.append(details);
        tr.append(source, originalCode, correctionCell, unit, roleCell, detailsCell);
        return tr;
    });
    elements.sourceTableBody.replaceChildren(...rows);
}

function unitLabel(record) {
    return record ? `${record.normalizedCode || "（無代號）"}　${record.unitName || "（無名稱）"} · ${record.sourceSheet}!${record.sourceRow}` : "";
}

function makeUnitSelect(row, side) {
    const select = node("select");
    select.dataset.action = "unit";
    select.dataset.row = row.id;
    select.dataset.side = side;
    const none = node("option", "", side === "oldRecord" ? "（未指定舊單位）" : "（未指定新單位）");
    none.value = "";
    select.append(none);
    const requiredRole = side === "oldRecord" ? "old" : "new";
    const choices = state.effectiveRecords.filter((record) => record.role === requiredRole);
    for (const record of choices) {
        const option = node("option");
        option.value = record.id;
        option.textContent = unitLabel(record);
        option.selected = row[side]?.id === record.id;
        select.append(option);
    }
    return select;
}

function rowColorClass(row) {
    if (row.conflict || row.judgment === "資料衝突") return "row-conflict";
    if (row.unclassifiedRecord) return "row-unclassified";
    if (row.smartFlowUnchanged) return "row-smartflow";
    if (row.judgment === "疑似對應" || row.judgment === "名稱相同候選" || (row.oldRecord && row.newRecord && !row.confirmed)) return "row-suspected";
    if (row.oldRecord && !row.newRecord) return "row-old-unmatched";
    if (row.newRecord && !row.oldRecord) return "row-new-unmatched";
    return "";
}

function makeUnitCell(row, side) {
    const cell = node("td");
    if (row.unclassifiedRecord) {
        const suggestedSide = row.suggestedRole === "old" ? "oldRecord" : "newRecord";
        if (side === suggestedSide) {
            const record = row.unclassifiedRecord;
            cell.append(
                node("strong", "", `初步判定${row.suggestedRole === "old" ? "舊" : "新"}單位（待覆核）`),
                node("span", "unit-option", unitLabel(record)),
                node("small", "source-ref", `${record.sourceFile} · ${record.sourceSheet}!${record.sourceRow}`)
            );
        } else {
            cell.append(node("span", "muted", "—"));
        }
        return cell;
    }
    cell.append(makeUnitSelect(row, side));
    const record = row[side];
    if (record) {
        const small = node("small", "source-ref", `${record.sourceFile} · ${record.sourceSheet}!${record.sourceRow}`);
        cell.append(small);
    }
    return cell;
}

function makeComparisonRow(row) {
    const tr = node("tr", rowColorClass(row));
    tr.dataset.row = row.id;
    tr.append(makeUnitCell(row, "oldRecord"), makeUnitCell(row, "newRecord"));
    const judgment = node("td", "judgment-cell", row.judgment);
    const sfLabel = row.smartFlowUnchanged
        ? "免換碼"
        : row.oldRecord && row.newRecord
            ? "需確認"
            : row.renameWithoutSource ? "更名；舊代號待確認" : "—";
    const sf = node("td", "", withReactivationHint(row, state.year, sfLabel));
    const reason = node("td", "reason-cell", row.reason || "—");
    if (row.unclassifiedRecord) {
        const record = row.unclassifiedRecord;
        reason.append(node("small", "source-ref", `待覆核來源：${record.sourceFile} · ${record.sourceSheet}!${record.sourceRow}`));
    }
    if (row.oldRecord || row.newRecord) {
        const sourceText = [
            row.oldRecord && `舊：${row.oldRecord.sourceSheet}!${row.oldRecord.sourceRow}`,
            row.newRecord && `新：${row.newRecord.sourceSheet}!${row.newRecord.sourceRow}`
        ].filter(Boolean).join(" · ");
        reason.append(node("small", "source-ref", sourceText));
    }
    const suggestedOldRecord = row.unclassifiedRecord && row.suggestedRole === "old" ? row.unclassifiedRecord : null;
    const suggestedNewRecord = row.unclassifiedRecord && row.suggestedRole === "new" ? row.unclassifiedRecord : null;
    const newRemark = node("td", "notes-cell", row.newRecord?.remark || suggestedNewRecord?.remark || "—");
    const oldRemark = node("td", "notes-cell", row.oldRecord?.remark || suggestedOldRecord?.remark || "—");
    const action = node("td", "confirm-control");
    if (row.unclassifiedRecord) {
        const role = node("select", "role-select");
        role.dataset.action = "classify";
        role.dataset.row = row.id;
        role.dataset.record = row.unclassifiedRecord.id;
        action.append(node(
            "small",
            "source-ref",
            `初步建議${row.suggestedRole === "old" ? "舊" : "新"}單位；請覆核後再選分類。`
        ));
        for (const [value, label] of [["review", "保留待分類"], ["old", "改列為舊單位"], ["new", "改列為新單位"]]) {
            const option = node("option", "", label);
            option.value = value;
            option.selected = recordRole(row.unclassifiedRecord, state.year, state.roleOverrides[row.unclassifiedRecord.id]) === value;
            role.append(option);
        }
        action.append(role);
    } else {
        const confirmLabel = node("label");
        const confirm = node("input");
        confirm.type = "checkbox";
        confirm.checked = row.confirmed;
        confirm.disabled = row.conflict || (!row.oldRecord && !row.newRecord);
        confirm.dataset.action = "confirm";
        confirm.dataset.row = row.id;
        confirmLabel.append(confirm, node("span", "", "已確認"));
        action.append(confirmLabel);
        const operation = node("button", `row-action${row.oldRecord && row.newRecord ? " danger" : ""}`,
            row.oldRecord && row.newRecord
                ? "取消配對"
                : row.confirmed ? "取消無對應確認" : "確認無對應");
        operation.type = "button";
        operation.dataset.action = row.oldRecord && row.newRecord
            ? "cancel"
            : row.confirmed ? "unconfirm-no-match" : "no-match";
        operation.dataset.row = row.id;
        operation.disabled = row.conflict && !(row.oldRecord && row.newRecord);
        action.append(operation);
    }
    if (row.touched && !row.oldRecord && !row.newRecord && !row.unclassifiedRecord) {
        const remove = node("button", "row-action danger", "移除此空白列");
        remove.type = "button";
        remove.dataset.action = "remove";
        remove.dataset.row = row.id;
        action.append(remove);
    }
    tr.append(judgment, sf, reason, newRemark, oldRemark, action);
    return tr;
}

function rowSearchText(row) {
    return [
        row.judgment, row.reason,
        withReactivationHint(row, state.year, ""),
        row.oldRecord?.normalizedCode, row.oldRecord?.unitName, row.oldRecord?.remark,
        row.newRecord?.normalizedCode, row.newRecord?.unitName, row.newRecord?.remark,
        row.unclassifiedRecord?.normalizedCode, row.unclassifiedRecord?.unitName,
        row.oldRecord?.sourceSheet, row.oldRecord?.sourceRow, row.newRecord?.sourceSheet, row.newRecord?.sourceRow
    ].join(" ").toLocaleLowerCase();
}

function renderJudgmentFilter() {
    const selected = elements.judgmentFilter.value;
    const judgments = [...new Set(state.rows.map((row) => row.judgment))].sort();
    elements.judgmentFilter.replaceChildren(node("option", "", "所有判定"));
    elements.judgmentFilter.firstElementChild.value = "";
    for (const judgment of judgments) {
        const option = node("option", "", judgment);
        option.value = judgment;
        elements.judgmentFilter.append(option);
    }
    elements.judgmentFilter.value = judgments.includes(selected) ? selected : "";
}

function renderComparisonRows() {
    const query = elements.searchInput.value.trim().toLocaleLowerCase();
    const judgment = elements.judgmentFilter.value;
    let rows = state.rows.filter((row) =>
        (!judgment || row.judgment === judgment) &&
        (!query || rowSearchText(row).includes(query))
    );
    const sort = elements.sortSelect.value;
    if (sort === "oldCode") rows = [...rows].sort((a, b) => (a.oldRecord?.normalizedCode ?? "").localeCompare(b.oldRecord?.normalizedCode ?? ""));
    if (sort === "newCode") rows = [...rows].sort((a, b) => (a.newRecord?.normalizedCode ?? "").localeCompare(b.newRecord?.normalizedCode ?? ""));
    if (sort === "judgment") rows = [...rows].sort((a, b) => a.judgment.localeCompare(b.judgment));
    if (sort === "source") {
        rows = sortComparisonRows(rows);
    } else {
        rows = [...rows.filter((row) => !row.smartFlowUnchanged), ...rows.filter((row) => row.smartFlowUnchanged)];
    }
    elements.comparisonTableBody.replaceChildren(...rows.map(makeComparisonRow));
    elements.visibleRowCount.textContent = `顯示 ${rows.length} / ${state.rows.length} 列 · 綠色列（若有）依規則排列於表格底部`;
}

function handleSourceChange(event) {
    const control = event.target;
    if (control.dataset.action === "code") {
        const id = control.dataset.record;
        const record = state.rawRecords.find((item) => item.id === id);
        if (!record) return;
        if (control.value === record.originalCode) delete state.codeOverrides[id];
        else state.codeOverrides[id] = control.value;
        rebuildRows();
    } else if (control.dataset.action === "role") {
        if (control.value === "auto") delete state.roleOverrides[control.dataset.record];
        else state.roleOverrides[control.dataset.record] = control.value;
        rebuildRows([control.dataset.record]);
    }
}

function handleComparisonChange(event) {
    const control = event.target;
    const row = state.rows.find((item) => item.id === (control.dataset.row ?? control.closest("tr")?.dataset.row));
    if (!row) return;
    if (control.dataset.action === "unit") {
        const id = control.value;
        row[control.dataset.side] = id ? state.effectiveRecords.find((record) => record.id === id) ?? null : null;
        row.touched = true;
        row.confidence = "";
        row.reason = "人工調整配對；請確認關係與備註是否一致。";
        row.judgment = row.oldRecord && row.newRecord
            ? "人工待確認"
            : row.oldRecord ? "舊單位無對應" : row.newRecord ? "新單位無對應" : "待分類";
        row.smartFlowUnchanged = Boolean(
            row.oldRecord?.normalizedCode &&
            row.newRecord?.normalizedCode &&
            row.oldRecord.normalizedCode.slice(0, 6) === row.newRecord.normalizedCode.slice(0, 6)
        );
        row.confirmed = false;
        row.conflict = false;
        if (row.oldRecord && row.newRecord) {
            row.conflict = pairHasConflict(row.oldRecord, row.newRecord, state.effectiveRecords);
            if (row.conflict) row.judgment = "資料衝突";
        }
        ensureRepresentedRows();
        updateResults();
    } else if (control.dataset.action === "classify") {
        state.roleOverrides[control.dataset.record] = control.value;
        rebuildRows([control.dataset.record]);
    } else if (control.dataset.action === "confirm") {
        if (control.checked && row.conflict) {
            control.checked = false;
            showStatus("此列仍有資料衝突，請先修正代號或取消衝突配對。", "error");
            return;
        }
        row.confirmed = control.checked;
        row.touched = true;
        updateResults();
    }
}

function ensureRepresentedRows() {
    const represented = new Set(state.rows.flatMap(rowRecords).map((record) => record.id));
    const analysis = analyzeRecords(state.effectiveRecords, state.year, state.roleOverrides);
    const byId = new Map(analysis.records.map((record) => [record.id, record]));
    for (const record of state.effectiveRecords) {
        if (!represented.has(record.id)) state.rows.push(makeStandaloneRow(byId.get(record.id) ?? record, analysis));
    }
}

function handleComparisonClick(event) {
    const button = event.target.closest("button[data-action]");
    if (!button) return;
    const row = state.rows.find((item) => item.id === button.dataset.row);
    if (!row) return;
    if (button.dataset.action === "cancel") {
        row.newRecord = null;
        row.touched = true;
        row.confidence = "";
        row.smartFlowUnchanged = false;
        row.confirmed = false;
        row.judgment = "舊單位無對應";
        row.reason = "人工取消錯誤配對；舊單位保留為無對應。";
        row.conflict = false;
        ensureRepresentedRows();
    } else if (button.dataset.action === "no-match") {
        row.confirmed = true;
        row.touched = true;
    } else if (button.dataset.action === "unconfirm-no-match") {
        row.confirmed = false;
        row.touched = true;
    } else if (button.dataset.action === "remove") {
        state.rows = state.rows.filter((item) => item.id !== row.id);
    }
    updateResults();
}

async function analyzeSelectedSheets() {
    try {
        const year = Number(elements.changeYear.value);
        if (!Number.isInteger(year) || year < 1900 || year > 9999) throw new Error("請輸入 1900 到 9999 之間的異動年度。");
        const profiles = state.profiles.filter((profile) => profile.include);
        if (profiles.length === 0) throw new Error("請至少選取一個工作表。");
        const issues = profiles.flatMap(validateProfile);
        if (issues.length) throw new Error(issues.join(" "));
        state.year = year;
        state.rawRecords = profiles.flatMap((profile) => readSheetRecords(profile, profile.mapping, state.file.name, window.XLSX));
        if (state.rawRecords.length === 0) throw new Error("所選工作表沒有表頭以下的資料列。");
        state.codeOverrides = {};
        state.roleOverrides = {};
        state.rows = [];
        state.nextManualId = 1;
        rebuildRows();
        showStatus(`完成本機分析：${state.rawRecords.length} 筆來源列。正在下載含待確認標示的 Excel 初稿。`, "success");
        elements.resultsPanel.scrollIntoView({ behavior: "smooth", block: "start" });
        await downloadResult(true);
    } catch (error) {
        showStatus(error instanceof Error ? error.message : "分析失敗，請檢查工作表與欄位選擇。", "error");
    }
}

function addComparisonRow() {
    state.rows.push({
        id: `manual-${state.nextManualId++}`,
        oldRecord: null,
        newRecord: null,
        unclassifiedRecord: null,
        judgment: "人工待確認",
        reason: "人工新增配對；完成選擇後請確認。",
        confidence: "",
        smartFlowUnchanged: false,
        conflict: false,
        confirmed: false,
        touched: true
    });
    updateResults();
    const last = elements.comparisonTableBody.lastElementChild;
    last?.scrollIntoView({ behavior: "smooth", block: "center" });
}

async function downloadResult(automatic = false) {
    try {
        const result = exportWorkbook(window.XLSX, state.effectiveRecords, state.rows, state.checks, state.year);
        const bytes = await writeStyledWorkbook(window.XLSX, result.workbook, result.stylePlan);
        const blob = new Blob([bytes], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
        const url = URL.createObjectURL(blob);
        const link = node("a");
        link.href = url;
        link.download = `organization-comparison-${state.year}.xlsx`;
        link.hidden = true;
        document.body.append(link);
        link.click();
        link.remove();
        setTimeout(() => URL.revokeObjectURL(url), 1000);
        showStatus(
            automatic
                ? "分析完成，Excel 初稿已開始自動下載；人工修正或確認後可再下載更新版。"
                : "整理結果已開始下載；原始檔案未被修改。",
            "success"
        );
    } catch (error) {
        showStatus(error instanceof Error ? error.message : "Excel 匯出失敗。", "error");
    }
}

elements.fileInput.addEventListener("change", (event) => loadFile(event.target.files?.[0]));
elements.dropZone.addEventListener("dragover", (event) => {
    event.preventDefault();
    elements.dropZone.classList.add("dragging");
});
elements.dropZone.addEventListener("dragleave", () => elements.dropZone.classList.remove("dragging"));
elements.dropZone.addEventListener("drop", (event) => {
    event.preventDefault();
    elements.dropZone.classList.remove("dragging");
    loadFile(event.dataTransfer.files?.[0]);
});
elements.sheetProfiles.addEventListener("change", updateProfileFromControl);
elements.analyzeButton.addEventListener("click", analyzeSelectedSheets);
elements.sourceTableBody.addEventListener("change", handleSourceChange);
elements.comparisonTableBody.addEventListener("change", handleComparisonChange);
elements.comparisonTableBody.addEventListener("click", handleComparisonClick);
elements.searchInput.addEventListener("input", renderComparisonRows);
elements.judgmentFilter.addEventListener("change", renderComparisonRows);
elements.sortSelect.addEventListener("change", renderComparisonRows);
elements.addRowButton.addEventListener("click", addComparisonRow);
elements.exportButton.addEventListener("click", () => downloadResult());

if (!window.XLSX) {
    showStatus("本機 Excel 解析元件未載入；請確認 tools/vendor/xlsx.full.min.js 存在。", "error");
}
