export const FIELD_DEFINITIONS = [
    { key: "code", label: "單位代號", aliases: ["單位代號", "單位代碼", "單位編號", "單位碼", "代號", "代碼", "unitcode", "orgcode"] },
    { key: "name", label: "單位名稱", aliases: ["單位名稱", "單位全名", "機構名稱", "unitname", "name"] },
    { key: "system", label: "體系", aliases: ["體系", "system"] },
    { key: "group", label: "群級", aliases: ["群級", "組別", "group"] },
    { key: "changeDate", label: "異動日期", aliases: ["異動日期", "異動日", "調整日期", "變更日期", "changedate"] },
    { key: "effectiveDate", label: "啟用日", aliases: ["啟用日", "啟用日期", "生效日", "生效日期", "effectivedate"] },
    { key: "endDate", label: "停用／裁撤日", aliases: ["停用日", "停用日期", "裁撤日", "裁撤日期", "終止日", "終止日期", "enddate"] },
    { key: "parentCode", label: "上層單位代號", aliases: ["上層單位代號", "上級單位代號", "父單位代號", "上層單位代碼", "上級單位代碼", "父單位代碼", "parentcode"] },
    { key: "parentUnit", label: "上層單位（名稱）", aliases: ["上層單位", "上級單位", "父單位", "parentunit"] },
    { key: "remark", label: "備註", aliases: ["備註", "異動說明", "remark", "notes"] }
];

const REQUIRED_FIELDS = ["code", "name"];
const OLD_END_DATES = (year) => new Set([`${year - 1}-12-31`, `${year}-01-01`]);
const NOTE_NAME_REVIEW_THRESHOLD = 0.85;
export function normalizeHeader(value) {
    return String(value ?? "")
        .normalize("NFKC")
        .toLowerCase()
        .replace(/[\s\u3000()[\]{}（）【】、，,。．:：/\\_-]/g, "");
}

export function normalizeCode(value) {
    return String(value ?? "").normalize("NFKC").trim().toUpperCase();
}

export function normalizeName(value) {
    return String(value ?? "")
        .normalize("NFKC")
        .toLowerCase()
        .replace(/[\s\u3000]/g, "");
}

function findHeaderColumn(headers, aliases) {
    const normalized = headers.map(normalizeHeader);
    const normalizedAliases = aliases.map(normalizeHeader);
    let matches = normalized
        .map((header, index) => normalizedAliases.includes(header) ? index : -1)
        .filter((index) => index >= 0);

    if (matches.length === 0) {
        matches = normalized
            .map((header, index) => normalizedAliases.some((alias) => alias.length >= 4 && header.includes(alias)) ? index : -1)
            .filter((index) => index >= 0);
    }

    return matches.length === 1 ? matches[0] : null;
}

export function detectColumnMapping(headers) {
    return Object.fromEntries(FIELD_DEFINITIONS.map(({ key, aliases }) => [
        key,
        findHeaderColumn(headers, aliases)
    ]));
}

export function detectHeaderRow(rows, firstRowNumber = 1) {
    let best = null;
    for (let index = 0; index < rows.length; index += 1) {
        const headers = rows[index] ?? [];
        const mapping = detectColumnMapping(headers);
        const matched = Object.values(mapping).filter((value) => value !== null).length;
        const hasRequired = REQUIRED_FIELDS.every((key) => mapping[key] !== null);
        if (!best || (hasRequired && !best.hasRequired) || (hasRequired === best.hasRequired && matched > best.matched)) {
            best = {
                rowNumber: firstRowNumber + index,
                headers,
                mapping,
                matched,
                hasRequired
            };
        }
    }
    return best;
}

function validDateParts(year, month, day) {
    const date = new Date(Date.UTC(year, month - 1, day));
    if (date.getUTCFullYear() !== year || date.getUTCMonth() !== month - 1 || date.getUTCDate() !== day) {
        return null;
    }
    return `${String(year).padStart(4, "0")}-${String(month).padStart(2, "0")}-${String(day).padStart(2, "0")}`;
}

export function parseDate(value) {
    if (value === null || value === undefined || value === "") return { value: "", invalid: false };
    if (value instanceof Date && !Number.isNaN(value.getTime())) {
        return { value: value.toISOString().slice(0, 10), invalid: false };
    }
    const text = String(value).trim();
    const match = text.match(/^(\d{4})\s*(?:[-/.]|年)\s*(\d{1,2})\s*(?:[-/.]|月)\s*(\d{1,2})\s*日?$/);
    const compact = text.match(/^(\d{4})(\d{2})(\d{2})$/);
    const parts = match ?? compact;
    if (!parts) return { value: "", invalid: true };
    const date = validDateParts(Number(parts[1]), Number(parts[2]), Number(parts[3]));
    return date ? { value: date, invalid: false } : { value: "", invalid: true };
}

export function recordRole(record, year, override) {
    if (override === "old" || override === "new") return override;
    if (override === "review") return "review";

    const effectiveDateIsNew = record.effectiveDate === `${year}-01-01`;
    if (record.endDate && OLD_END_DATES(year).has(record.endDate)) return effectiveDateIsNew ? "review" : "old";
    if (effectiveDateIsNew && !record.endDate) return "new";
    if (effectiveDateIsNew) return "review";
    if (record.changeDate && record.changeDate.startsWith(`${year}-`)) return "review";
    return "review";
}

function hasPositiveRenameRemark(note) {
    const text = String(note ?? "");
    return /更名|改名/.test(text) &&
        !/(?:尚未|未|無|沒有|非|不(?:再)?|取消|撤銷)\s*(?:更名|改名)|(?:更名|改名)\s*(?:取消|撤銷|作廢)/.test(text);
}

export function withReactivationHint(row, year, smartFlowLabel) {
    const record = row.newRecord ?? (row.suggestedRole === "new" ? row.unclassifiedRecord : null);
    const date = `${year}-01-01`;
    const possibleReactivation = record &&
        record.changeDate === date &&
        record.effectiveDate === date &&
        hasPositiveRenameRemark(record.remark);
    if (!possibleReactivation) return smartFlowLabel;
    return row.oldRecord && row.newRecord
        ? `${smartFlowLabel}；舊單位復效(待確認)`
        : "更名；舊單位復效(待確認)";
}

function isExistingUnitChange(record, year) {
    const note = String(record.remark ?? "");
    const transferMentioned = /改隸|轉隸/.test(note) &&
        !/(?:尚未|未|無|沒有|非|不(?:再)?|取消|撤銷)\s*(?:改隸|轉隸)|(?:改隸|轉隸)\s*(?:取消|撤銷|作廢)/.test(note);
    const renameMentioned = hasPositiveRenameRemark(note);
    const endDateIsKnownBlank = record.endDateFieldPresent === true &&
        !String(record.endDate ?? "").trim() &&
        !(record.parseWarnings ?? []).some((warning) =>
            /停用／裁撤日 (?:無法解析|儲存格是公式)/.test(warning)
        );
    return Boolean(
            (transferMentioned || renameMentioned) &&
        endDateIsKnownBlank &&
        record.changeDate?.startsWith(`${year}-`) &&
        record.effectiveDate &&
        record.effectiveDate < `${year}-01-01`
    );
}

function suggestUnclassifiedRole(record, year) {
    const remark = String(record.remark ?? "");
    if (record.effectiveDate === `${year}-01-01`) return "new";
    if (isExistingUnitChange(record, year)) return "old";
    if (hasPositiveRenameRemark(remark)) return "new";
    const hasAdditionText = remark.includes("新增") &&
        !/(?:尚未|未|無|沒有|非|不|取消|撤銷)\s*新增|新增\s*(?:取消|撤銷|作廢)/.test(remark);
    const endDateIsKnownBlank = record.endDateFieldPresent === true &&
        !String(record.endDate ?? "").trim() &&
        !(record.parseWarnings ?? []).some((warning) =>
            /停用／裁撤日 (?:無法解析|儲存格是公式)/.test(warning)
        );
    return hasAdditionText && endDateIsKnownBlank ? "new" : "old";
}

export function smartFlowCode(code) {
    return normalizeCode(code).slice(0, 6);
}

export function createEffectiveRecords(records, codeOverrides = {}) {
    return records.map((record) => {
        const code = Object.hasOwn(codeOverrides, record.id)
            ? codeOverrides[record.id]
            : record.originalCode;
        return { ...record, correctedCode: code, normalizedCode: normalizeCode(code) };
    });
}

function noteCodes(note) {
    const pattern = /(?:(?:改隸|轉隸)(?:更為)?|改為|更為|改設|轉為|承接|併入|編入|調整為)\s*[:：]?\s*([A-Z0-9]{4,12})/gi;
    return [...new Set([...String(note ?? "").matchAll(pattern)].map((match) => normalizeCode(match[1])))];
}

function noteTargetNames(note) {
    const pattern = /(?:(?:改隸|轉隸)(?:更為)?|改為|更為|改設|轉為|承接|併入|編入|調整為)\s*[:：]?\s*([^，,。；;！!？?\r\n]+)/gi;
    const names = [...String(note ?? "").matchAll(pattern)]
        .map((match) => match[1].trim().replace(/^[「『"'“”]+|[」』"'“”]+$/g, "").trim())
        .filter((name) => name && !/^[A-Z0-9]{4,12}$/i.test(name));
    return [...new Map(names.map((name) => [normalizeName(name), name])).values()];
}

function notesContradict(oldRecord, newRecord) {
    const oldNote = String(oldRecord.remark ?? "");
    const newNote = String(newRecord.remark ?? "");
    const closed = /(?:裁撤|停用|廢止|解散)/.test(oldNote);
    const activeDespiteClosure = /(?:未裁撤|未停用|未解散|續存|保留|維持原狀)/.test(newNote);
    const active = /(?:續存|保留|維持原狀|未裁撤|未停用)/.test(oldNote);
    const closedDespiteActive = /(?:裁撤|停用|廢止|解散)/.test(newNote) && !/(?:未裁撤|未停用|未解散)/.test(newNote);
    const oldTargets = noteCodes(oldNote);
    const newTargets = noteCodes(newNote);
    const targetConflict = oldTargets.length > 0 && newTargets.length > 0 &&
        oldTargets.some((code) => !newTargets.includes(code));
    return (closed && activeDespiteClosure) || (active && closedDespiteActive) || targetConflict;
}

function nameSimilarity(left, right) {
    const a = [...normalizeName(left)];
    const b = [...normalizeName(right)];
    if (a.length < 2 || b.length < 2) return 0;
    const pairs = (chars) => {
        const result = new Map();
        for (let index = 0; index < chars.length - 1; index += 1) {
            const pair = chars[index] + chars[index + 1];
            result.set(pair, (result.get(pair) ?? 0) + 1);
        }
        return result;
    };
    const leftPairs = pairs(a);
    const rightPairs = pairs(b);
    let intersection = 0;
    for (const [pair, count] of leftPairs) intersection += Math.min(count, rightPairs.get(pair) ?? 0);
    return (2 * intersection) / (a.length + b.length - 2);
}

function sameParent(left, right) {
    const leftParent = normalizeCode(left.parentCode) || normalizeName(left.parentUnit);
    const rightParent = normalizeCode(right.parentCode) || normalizeName(right.parentUnit);
    return Boolean(leftParent && rightParent && leftParent === rightParent);
}

function noteNameEvidence(oldRecord, newRecord, candidates) {
    const targetNames = noteTargetNames(oldRecord.remark);
    if (targetNames.length !== 1) return "";
    const targetName = targetNames[0];
    const matchingTargets = candidates.filter((record) =>
        nameSimilarity(targetName, record.unitName) >= NOTE_NAME_REVIEW_THRESHOLD
    );
    if (matchingTargets.length !== 1 || matchingTargets[0].id !== newRecord.id) return "";
    const score = Math.round(nameSimilarity(targetName, newRecord.unitName) * 100);
    return `舊單位備註指定名稱「${targetName}」與新單位名稱相似度 ${score}%；仍待人工確認。`;
}

function addRow(rows, oldRecord, newRecord, fields = {}) {
    const oldCode = oldRecord?.normalizedCode ?? "";
    const newCode = newRecord?.normalizedCode ?? "";
    const sameSmartFlow = Boolean(oldCode && newCode && smartFlowCode(oldCode) === smartFlowCode(newCode));
    const conflict = Boolean(fields.conflict || (oldRecord && newRecord && notesContradict(oldRecord, newRecord)));
    let judgment = fields.judgment ?? (oldRecord ? "無對應新單位" : "無對應舊單位");
    if (conflict) judgment = "資料衝突";
    rows.push({
        id: `row-${rows.length + 1}`,
        oldRecord: oldRecord ?? null,
        newRecord: newRecord ?? null,
        unclassifiedRecord: null,
        judgment,
        reason: fields.reason ?? "",
        confidence: fields.confidence ?? "",
        smartFlowUnchanged: sameSmartFlow,
        renameWithoutSource: Boolean(fields.renameWithoutSource),
        conflict,
        confirmed: Boolean(fields.confirmed && !conflict),
        touched: false
    });
}

export function analyzeRecords(records, year, roleOverrides = {}) {
    const effectiveRecords = records.map((record) => ({
        ...record,
        role: recordRole(record, year, roleOverrides[record.id])
    }));
    const codeGroups = new Map();
    for (const record of effectiveRecords) {
        if (!record.normalizedCode) continue;
        const group = codeGroups.get(record.normalizedCode) ?? [];
        group.push(record);
        codeGroups.set(record.normalizedCode, group);
    }
    const duplicateCodes = [...codeGroups.entries()].filter(([, group]) => group.length > 1);
    const duplicateIds = new Set(duplicateCodes.flatMap(([, group]) => group.map((record) => record.id)));
    const oldRecords = effectiveRecords.filter((record) => record.role === "old");
    const newRecords = effectiveRecords.filter((record) => record.role === "new");
    const eligibleOld = oldRecords.filter((record) => record.normalizedCode && record.unitName);
    const eligibleNew = newRecords.filter((record) => record.normalizedCode && record.unitName);
    const rows = [];
    const usedOld = new Set();
    const usedNew = new Set();
    const conflictReasons = new Map();
    const explicitConflictIds = new Set();
    const markConflict = (record, reason) => {
        conflictReasons.set(record.id, [...(conflictReasons.get(record.id) ?? []), reason]);
    };
    const markExplicitConflict = (record, reason) => {
        explicitConflictIds.add(record.id);
        markConflict(record, reason);
    };
    const edges = [];

    for (const oldRecord of eligibleOld) {
        const codes = noteCodes(oldRecord.remark);
        for (const code of codes) {
            const targets = eligibleNew.filter((record) => record.normalizedCode === code);
            if (targets.length === 0) {
                markExplicitConflict(oldRecord, `備註指定新代號 ${code}，但有效新單位中找不到此代號。`);
            } else if (targets.length !== 1 || codeGroups.get(code)?.length !== 1 || codeGroups.get(oldRecord.normalizedCode)?.length !== 1) {
                markExplicitConflict(oldRecord, `備註指定代號 ${code}，但來源或目標代號不唯一。`);
                targets.forEach((record) => markExplicitConflict(record, `收到不唯一的明確對應代號 ${code}。`));
            } else {
                edges.push({ oldRecord, newRecord: targets[0], type: "explicit", reason: `舊單位備註明確指定新代號 ${code}。` });
            }
        }
        const targetNames = noteTargetNames(oldRecord.remark);
        for (const targetName of targetNames) {
            const normalizedName = normalizeName(targetName);
            const targets = eligibleNew.filter((record) => normalizeName(record.unitName) === normalizedName);
            if (targets.length > 1) {
                markExplicitConflict(oldRecord, `備註指定新單位名稱「${targetName}」，但有效新單位中有多筆同名單位。`);
                targets.forEach((record) => markExplicitConflict(record, `收到不唯一的明確對應名稱「${targetName}」。`));
                for (const edge of edges.filter((item) => item.oldRecord.id === oldRecord.id)) edge.conflict = true;
                continue;
            }
            if (targets.length === 0) continue;
            if (codeGroups.get(oldRecord.normalizedCode)?.length !== 1 ||
                codeGroups.get(targets[0].normalizedCode)?.length !== 1) {
                markExplicitConflict(oldRecord, `備註指定新單位名稱「${targetName}」，但來源或目標代號不唯一。`);
                markExplicitConflict(targets[0], `收到來源代號不唯一的明確對應名稱「${targetName}」。`);
                for (const edge of edges.filter((item) => item.oldRecord.id === oldRecord.id)) edge.conflict = true;
                continue;
            }
            const existingEdge = edges.find((edge) =>
                edge.oldRecord.id === oldRecord.id && edge.newRecord.id === targets[0].id
            );
            if (existingEdge) {
                existingEdge.reason += ` 備註亦明確指定新單位名稱「${targetName}」。`;
            } else {
                edges.push({
                    oldRecord,
                    newRecord: targets[0],
                    type: "explicit",
                    reason: `舊單位備註明確指定新單位名稱「${targetName}」。`
                });
            }
        }
        if (codes.length > 1) {
            markExplicitConflict(oldRecord, "備註中有多個明確指定的新代號。");
            for (const edge of edges.filter((item) => item.oldRecord.id === oldRecord.id)) edge.conflict = true;
        }
        if (targetNames.length > 1) {
            markExplicitConflict(oldRecord, "備註中有多個明確指定的新單位名稱。");
            for (const edge of edges.filter((item) => item.oldRecord.id === oldRecord.id)) edge.conflict = true;
        }
    }

    const explicitEdges = edges.filter((edge) => edge.type === "explicit");
    const explicitOldCounts = new Map();
    const explicitNewCounts = new Map();
    for (const edge of explicitEdges) {
        explicitOldCounts.set(edge.oldRecord.id, (explicitOldCounts.get(edge.oldRecord.id) ?? 0) + 1);
        explicitNewCounts.set(edge.newRecord.id, (explicitNewCounts.get(edge.newRecord.id) ?? 0) + 1);
    }
    for (const edge of explicitEdges) {
        if ((explicitOldCounts.get(edge.oldRecord.id) ?? 0) > 1 || (explicitNewCounts.get(edge.newRecord.id) ?? 0) > 1) {
            edge.conflict = true;
            markExplicitConflict(edge.oldRecord, "明確對應存在一對多或多對一衝突。");
            markExplicitConflict(edge.newRecord, "明確對應存在一對多或多對一衝突。");
        }
    }

    const addEdgeRows = (candidateEdges, type, judgment, reasonPrefix, pending = false) => {
        const availableEdges = candidateEdges.filter((edge) =>
            !usedOld.has(edge.oldRecord.id) && !usedNew.has(edge.newRecord.id)
        );
        const oldCounts = new Map();
        const newCounts = new Map();
        for (const edge of availableEdges) {
            oldCounts.set(edge.oldRecord.id, (oldCounts.get(edge.oldRecord.id) ?? 0) + 1);
            newCounts.set(edge.newRecord.id, (newCounts.get(edge.newRecord.id) ?? 0) + 1);
        }
        for (const edge of availableEdges) {
            const pairConflict = Boolean(edge.conflict ||
                duplicateIds.has(edge.oldRecord.id) ||
                duplicateIds.has(edge.newRecord.id) ||
                (oldCounts.get(edge.oldRecord.id) ?? 0) > 1 ||
                (newCounts.get(edge.newRecord.id) ?? 0) > 1);
            const reason = edge.reason ?? reasonPrefix;
            addRow(rows, edge.oldRecord, edge.newRecord, {
                judgment,
                reason: pairConflict ? `${reason} 關係或代號不唯一，需人工處理。` : reason,
                confidence: type,
                conflict: pairConflict,
                confirmed: type === "explicit" && !pairConflict && !pending
            });
            usedOld.add(edge.oldRecord.id);
            usedNew.add(edge.newRecord.id);
        }
    };

    addEdgeRows(explicitEdges, "explicit", "明確對應", "", false);

    const availableOld = () => eligibleOld.filter((record) => !usedOld.has(record.id) && !duplicateIds.has(record.id));
    const availableNew = () => eligibleNew.filter((record) => !usedNew.has(record.id) && !duplicateIds.has(record.id));
    const groupBy = (items, keyOf) => {
        const groups = new Map();
        for (const item of items) {
            const key = keyOf(item);
            if (!key) continue;
            const group = groups.get(key) ?? [];
            group.push(item);
            groups.set(key, group);
        }
        return groups;
    };

    const oldPrefixes = groupBy(availableOld().filter((record) => record.normalizedCode.length >= 6), (record) => smartFlowCode(record.normalizedCode));
    const newPrefixes = groupBy(availableNew().filter((record) => record.normalizedCode.length >= 6), (record) => smartFlowCode(record.normalizedCode));
    const prefixEdges = [];
    for (const [prefix, oldGroup] of oldPrefixes) {
        const newGroup = newPrefixes.get(prefix) ?? [];
        if (newGroup.length === 0) continue;
        if (oldGroup.length === 1 && newGroup.length === 1) {
            prefixEdges.push({ oldRecord: oldGroup[0], newRecord: newGroup[0], type: "smartflow", reason: `SmartFlow 前六碼相同（${prefix}）；僅表示免換碼，其他組織異動仍須另行確認。` });
        } else {
            [...oldGroup, ...newGroup].forEach((record) => markConflict(record, `SmartFlow 前六碼 ${prefix} 對應到多筆單位。`));
        }
    }
    addEdgeRows(prefixEdges, "smartflow", "SmartFlow免換碼", "", true);

    const oldNames = groupBy(availableOld(), (record) => normalizeName(record.unitName));
    const newNames = groupBy(availableNew(), (record) => normalizeName(record.unitName));
    const exactNameEdges = [];
    for (const [name, oldGroup] of oldNames) {
        const newGroup = newNames.get(name) ?? [];
        if (newGroup.length === 0) continue;
        if (oldGroup.length === 1 && newGroup.length === 1) {
            exactNameEdges.push({ oldRecord: oldGroup[0], newRecord: newGroup[0], type: "name", reason: "單位名稱完全相同；高可信候選，仍待人工確認。" });
        } else {
            [...oldGroup, ...newGroup].forEach((record) => markConflict(record, "同名單位不只一筆，不自動選擇對應。"));
        }
    }
    addEdgeRows(exactNameEdges, "name", "名稱相同候選", "", true);

    const fuzzyEdges = [];
    const fuzzyOld = availableOld();
    const fuzzyNew = availableNew();
    for (const oldRecord of fuzzyOld) {
        const candidates = fuzzyNew
            .filter((newRecord) => normalizeName(oldRecord.unitName) !== normalizeName(newRecord.unitName))
            .map((newRecord) => {
                const parentMatch = sameParent(oldRecord, newRecord);
                return {
                    oldRecord,
                    newRecord,
                    parentMatch,
                    score: Math.min(1, nameSimilarity(oldRecord.unitName, newRecord.unitName) + (parentMatch ? 0.1 : 0))
                };
            })
            .filter((candidate) => candidate.score >= 0.58)
            .sort((left, right) => right.score - left.score)
            .slice(0, 3);
        for (const candidate of candidates) {
            const noteEvidence = noteNameEvidence(oldRecord, candidate.newRecord, fuzzyNew);
            fuzzyEdges.push({
                ...candidate,
                type: "similarity",
                reason: `名稱相似度 ${Math.round(candidate.score * 100)}%${candidate.parentMatch ? "，且上層單位欄位相同" : ""}；僅供人工確認，不視為確定對應。${noteEvidence ? ` ${noteEvidence}` : ""}`
            });
        }
    }
    addEdgeRows(fuzzyEdges, "similarity", "疑似對應", "", true);

    for (const record of oldRecords) {
        if (usedOld.has(record.id)) continue;
        const reasons = conflictReasons.get(record.id) ?? [];
        const duplicateReason = duplicateIds.has(record.id) ? "代號重複，已停用自動配對。" : "";
        const qualityReason = !record.normalizedCode || !record.unitName ? "代號或名稱缺漏，無法可靠配對。" : "";
        addRow(rows, record, null, {
            judgment: duplicateReason || reasons.length > 0 || qualityReason ? "資料衝突" : "無對應新單位",
            reason: [...new Set([duplicateReason, ...reasons, qualityReason, "未找到可靠的新單位候選。"].filter(Boolean))].join(" "),
            conflict: Boolean(duplicateReason || reasons.length > 0 || qualityReason)
        });
        usedOld.add(record.id);
    }
    for (const record of newRecords) {
        if (usedNew.has(record.id)) continue;
        const reasons = conflictReasons.get(record.id) ?? [];
        const duplicateReason = duplicateIds.has(record.id) ? "代號重複，已停用自動配對。" : "";
        const qualityReason = !record.normalizedCode || !record.unitName ? "代號或名稱缺漏，無法可靠配對。" : "";
        const renameWithoutSource = hasPositiveRenameRemark(record.remark);
        const dateReason = record.effectiveDate === `${year}-01-01`
            ? record.endDate
                ? "按照啟用日初步判斷為新單位，但裁撤日有值，日期衝突，請人工確認。"
                : "按照啟用日判斷為新單位；請人工確認。"
            : "";
        const unmatchedReason = renameWithoutSource
            ? "備註標示更名，但目前未找到可配對的舊單位；SmartFlow 代號是否變更待確認。"
            : "未找到可靠的舊單位候選。";
        addRow(rows, null, record, {
            judgment: duplicateReason || reasons.length > 0 || qualityReason ? "資料衝突" : "無對應舊單位",
            reason: [...new Set([duplicateReason, ...reasons, qualityReason, dateReason, unmatchedReason].filter(Boolean))].join(" "),
            renameWithoutSource,
            conflict: Boolean(duplicateReason || reasons.length > 0 || qualityReason)
        });
        usedNew.add(record.id);
    }
    for (const record of effectiveRecords.filter((item) => item.role !== "old" && item.role !== "new")) {
        const existingUnitChange = isExistingUnitChange(record, year);
        const suggestedRole = suggestUnclassifiedRole(record, year);
        const suggestionReason = existingUnitChange
            ? `${hasPositiveRenameRemark(record.remark) ? "既有單位更名" : "既有單位改隸"}；代號暫維持，請確認 SmartFlow 隸屬／簽核設定。`
            : suggestedRole === "new"
            ? record.effectiveDate === `${year}-01-01`
                ? record.endDate
                    ? "按照啟用日初步判斷為新單位，但裁撤日有值，日期衝突，請人工確認。"
                    : "按照啟用日判斷為新單位；請人工確認。"
                : hasPositiveRenameRemark(record.remark)
                    ? "備註標示更名，暫列新單位；目前未找到舊單位配對，請人工確認 SmartFlow 代號。"
                    : "程式初步放在新單位欄（備註含「新增」且裁撤日欄存在並空白）；不是確認結果，需人工覆核。"
            : "程式初步放在舊單位欄（未同時符合新單位線索）；不是確認結果，需人工覆核。";
        const classificationReason = suggestedRole === "new" || existingUnitChange
            ? ""
            : record.changeDate?.startsWith(`${year}-`)
                ? "異動日期落在設定年度，但啟用／裁撤日期不足以可靠判斷新舊；請手動分類。"
                : "日期資料不足以判斷新舊；請手動分類或保留為待處理。";
        const warningReason = record.parseWarnings?.length ? ` ${record.parseWarnings.join(" ")}` : "";
        const row = {
            id: `row-${rows.length + 1}`,
            oldRecord: null,
            newRecord: null,
            unclassifiedRecord: record,
            suggestedRole,
            renameWithoutSource: suggestedRole === "new" && hasPositiveRenameRemark(record.remark),
            judgment: "待分類",
            reason: `${classificationReason}${classificationReason ? " " : ""}${suggestionReason}${warningReason}`,
            confidence: "",
            smartFlowUnchanged: false,
            conflict: Boolean(!record.normalizedCode || !record.unitName || record.parseWarnings?.length),
            confirmed: false,
            touched: false
        };
        rows.push(row);
    }

    for (const row of rows) {
        if (row.oldRecord && row.newRecord && notesContradict(row.oldRecord, row.newRecord)) {
            row.conflict = true;
            row.confirmed = false;
            row.judgment = "資料衝突";
            row.reason += " 新舊備註互相矛盾。";
        }
    }
    for (const record of effectiveRecords) {
        record.explicitMappingConflict = explicitConflictIds.has(record.id);
        record.explicitMappingTargetIds = explicitEdges
            .filter((edge) => edge.oldRecord.id === record.id && !edge.conflict)
            .map((edge) => edge.newRecord.id);
    }

    return {
        records: effectiveRecords,
        rows,
        duplicateCodes,
        duplicateCodeGroups: duplicateCodes.length,
        conflictingDuplicateGroups: duplicateCodes.filter(([, group]) => new Set(group.map((record) => normalizeName(record.unitName))).size > 1).length
    };
}

export function sortComparisonRows(rows) {
    return rows
        .map((row, index) => ({ row, index }))
        .sort((left, right) => Number(left.row.smartFlowUnchanged) - Number(right.row.smartFlowUnchanged) || left.index - right.index)
        .map(({ row }) => row);
}

export function recordHasConflict(record, records) {
    if (!record.normalizedCode || !record.unitName || record.parseWarnings?.length) return true;
    return records.filter((item) => item.normalizedCode === record.normalizedCode).length > 1;
}

export function pairHasConflict(oldRecord, newRecord, records) {
    return recordHasConflict(oldRecord, records) ||
        recordHasConflict(newRecord, records) ||
        hasExplicitMappingConflict({ oldRecord, newRecord });
}

function rowRecords(row) {
    return [row.oldRecord, row.newRecord, row.unclassifiedRecord].filter(Boolean);
}

export function hasExplicitMappingConflict(row) {
    return rowRecords(row).some((record) => record.explicitMappingConflict) ||
        Boolean(row.oldRecord && row.newRecord && (
            notesContradict(row.oldRecord, row.newRecord) ||
            (row.oldRecord.explicitMappingTargetIds?.length > 0 &&
                !row.oldRecord.explicitMappingTargetIds.includes(row.newRecord.id))
        ));
}

export function runIntegrityChecks(records, rows, year, roleOverrides = {}) {
    const appearances = new Map(records.map((record) => [record.id, 0]));
    for (const row of rows) {
        for (const record of rowRecords(row)) {
            if (appearances.has(record.id)) appearances.set(record.id, appearances.get(record.id) + 1);
        }
    }
    const missing = records.filter((record) => !appearances.get(record.id));
    const codeGroups = groupRecordsBy(records, (record) => record.normalizedCode);
    const duplicates = [...codeGroups.values()].filter((group) => group.length > 1);
    const unprocessed = records.filter((record) => {
        const role = recordRole(record, year, roleOverrides[record.id]);
        return (role !== "old" && role !== "new") ||
            !record.normalizedCode ||
            !record.unitName ||
            Boolean(record.parseWarnings?.length);
    });
    const targetCounts = new Map();
    const sourceCounts = new Map();
    for (const row of rows) {
        if (row.oldRecord && row.newRecord) {
            const newIds = targetCounts.get(row.newRecord.id) ?? new Set();
            newIds.add(row.oldRecord.id);
            targetCounts.set(row.newRecord.id, newIds);
            const oldIds = sourceCounts.get(row.oldRecord.id) ?? new Set();
            oldIds.add(row.newRecord.id);
            sourceCounts.set(row.oldRecord.id, oldIds);
        }
    }
    const manyToOne = [...targetCounts.values()].filter((ids) => ids.size > 1).length;
    const oneToMany = [...sourceCounts.values()].filter((ids) => ids.size > 1).length;
    const unresolved = rows.filter((row) =>
        row.conflict || !row.confirmed || row.unclassifiedRecord
    );
    const check = (id, label, status, detail) => ({ id, label, status, detail });
    return [
        check("coverage", "所有來源資料皆出現在整理結果", missing.length ? "FAIL" : "PASS",
            missing.length ? `有 ${missing.length} 筆來源列未出現在對照表。` : "每筆來源列均可追溯至整理結果。"),
        check("duplicates", "來源代號沒有重複", duplicates.length ? "FAIL" : "PASS",
            duplicates.length ? `偵測到 ${duplicates.length} 組重複代號，需修正或確認。` : "未偵測到重複代號。"),
        check("processed", "來源資料已分類且必要欄位完整", unprocessed.length ? "FAIL" : "PASS",
            unprocessed.length ? `有 ${unprocessed.length} 筆資料待分類、缺少代號／名稱或包含無法解析值。` : "資料已分類且代號、名稱欄位完整。"),
        check("many-to-one", "沒有多個舊單位指向同一新單位", manyToOne ? "WARNING" : "PASS",
            manyToOne ? `有 ${manyToOne} 個新單位被多個舊單位指向，需人工確認。` : "未發現多對一關係。"),
        check("one-to-many", "沒有一個舊單位指向多個新單位", oneToMany ? "WARNING" : "PASS",
            oneToMany ? `有 ${oneToMany} 個舊單位指向多個新單位，需人工確認。` : "未發現一對多關係。"),
        check("unresolved", "沒有未確認的衝突或候選配對", unresolved.length ? "WARNING" : "PASS",
            unresolved.length ? `有 ${unresolved.length} 筆衝突、候選配對或待分類資料。` : "所有配對均已確認，沒有待處理衝突。")
    ];
}

function groupRecordsBy(records, keyOf) {
    const groups = new Map();
    for (const record of records) {
        const key = keyOf(record);
        if (!key) continue;
        const group = groups.get(key) ?? [];
        group.push(record);
        groups.set(key, group);
    }
    return groups;
}

export function summarize(records, rows, checks) {
    const uniqueCodes = new Set(records.map((record) => record.normalizedCode).filter(Boolean));
    const explicit = rows.filter((row) => row.confidence === "explicit" && !row.conflict).length;
    const suspicious = rows.filter((row) => row.judgment === "疑似對應").length;
    const oldUnmatched = rows.filter((row) => row.judgment === "無對應新單位" && row.oldRecord && !row.newRecord && !row.unclassifiedRecord).length;
    const newUnmatched = rows.filter((row) => row.judgment === "無對應舊單位" && row.newRecord && !row.oldRecord && !row.unclassifiedRecord).length;
    const smartFlow = rows.filter((row) => row.smartFlowUnchanged).length;
    const status = checks.some((item) => item.status === "FAIL")
        ? "FAIL"
        : checks.some((item) => item.status === "WARNING") ? "WARNING" : "PASS";
    return {
        sourceRows: records.length,
        uniqueCodes: uniqueCodes.size,
        explicit,
        suspicious,
        oldUnmatched,
        newUnmatched,
        smartFlow,
        duplicateCodeGroups: [...groupRecordsBy(records, (record) => record.normalizedCode).values()].filter((group) => group.length > 1).length,
        status
    };
}
