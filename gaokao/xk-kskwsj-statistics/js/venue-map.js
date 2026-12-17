/**
 * 考点名称映射（读取现有工具写入 localStorage 的 KV 映射）
 *
 * 存储键（与 gaokao/data-statistics 工具一致）：
 *   exam-data-statistics:bmd-map:v1     数组 [{code, name}]，除报名点代码外也包含考点代码（04xxxx）
 *   exam-data-statistics:county-map:v1  数组 [{code, name}]，县区代码（36/38/39/40/41/42）
 *
 * 统计只看考务数据中各科的 KD_xx（考点代码）列，不使用 BMD（报名点）列；
 * 因此这里也只索引考点代码（04xxxx），报名点代码（6xxxx）等一律忽略，避免报名点与考点不一一对应导致错名。
 *
 * 考点名称匹配优先级：
 *   1. 考点代码精确匹配（如 043601 → 嘉兴市第一中学）
 *   2. 仅忽略前导 0 后一一匹配（其余字符必须完全一致，如 43601 与 043601）
 *   3. 2026 模板名称兜底（仅市本级 9 个考点）
 *   4. 仍未命中 → “未配置名称（考点代码）”
 * 同一考点代码对应多个名称、或不同考点代码对应同一名称时，均在异常区提示。
 */
(function (root, factory) {
    const api = factory(root);
    if (typeof module === "object" && module.exports) module.exports = api;
    root.XkVenueMap = api;
})(typeof window !== "undefined" ? window : globalThis, function (root) {
    "use strict";

    const CFG = root.XkConfig;

    /** bmd-map 键沿用现有工具的存储名；读取时只取其中 04xxxx 考点代码条目 */
    const STORAGE_KEYS = {
        venue: "exam-data-statistics:bmd-map:v1",
        county: "exam-data-statistics:county-map:v1"
    };

    const RECOMMENDED_URL = "http://localhost:63342/gaokao/xk-kskwsj-statistics/index.html";

    /** 考点代码只认 04 + 4 位数字，或去掉前导 0 后的 4 + 4 位数字 */
    const VENUE_CODE_RE = /^0?4\d{4}$/;

    const TEMPLATE_BY_CODE = Object.create(null);
    const TEMPLATE_BY_NORM = Object.create(null);
    CFG.CITY_VENUES.forEach(function (v) {
        TEMPLATE_BY_CODE[v.code] = v.templateName;
        TEMPLATE_BY_NORM[normalizeCode(v.code)] = v.templateName;
    });

    function cellText(v) {
        if (v === null || v === undefined) return "";
        return String(v).replace(/\u00a0/g, " ").trim();
    }

    /** 仅去掉前导 0，用于“忽略前导 0”的匹配；其余字符必须完全一致 */
    function normalizeCode(code) {
        const s = cellText(code);
        if (!s) return "";
        const stripped = s.replace(/^0+/, "");
        return stripped || "0";
    }

    function isVenueCode(code) {
        return VENUE_CODE_RE.test(cellText(code));
    }

    function getDefaultStorage() {
        try {
            return typeof localStorage !== "undefined" ? localStorage : null;
        } catch (e) {
            return null;
        }
    }

    function readKey(storage, key) {
        if (!storage) {
            return { ok: false, rows: [], error: "当前环境不支持 localStorage", missing: false };
        }
        let raw;
        try {
            raw = storage.getItem(key);
        } catch (e) {
            return { ok: false, rows: [], error: e && e.message ? e.message : String(e), missing: false };
        }
        if (raw === null || raw === undefined) {
            return { ok: true, rows: [], error: "", missing: true };
        }
        let parsed;
        try {
            parsed = JSON.parse(raw);
        } catch (e) {
            return { ok: false, rows: [], error: "映射 JSON 解析失败：" + (e && e.message ? e.message : e), missing: false };
        }
        if (!Array.isArray(parsed)) {
            return { ok: false, rows: [], error: "映射值不是数组", missing: false };
        }
        const rows = [];
        parsed.forEach(function (item) {
            if (!item || typeof item !== "object") return;
            const code = cellText(item.code);
            const name = cellText(item.name);
            if (!code) return;
            rows.push({ code: code, name: name });
        });
        return { ok: true, rows: rows, error: "", missing: false };
    }

    function buildIndex(rows) {
        const exact = new Map();     // code -> [name...]
        const byNorm = new Map();    // normalizeCode(code) -> [{code, name}...]
        const conflicts = [];
        (rows || []).forEach(function (row) {
            if (!row || !row.code) return;
            if (!exact.has(row.code)) exact.set(row.code, []);
            exact.get(row.code).push(row.name || "");
            const nk = normalizeCode(row.code);
            if (!byNorm.has(nk)) byNorm.set(nk, []);
            byNorm.get(nk).push(row);
        });
        exact.forEach(function (names, code) {
            const uniq = Array.from(new Set(names.filter(Boolean)));
            if (uniq.length > 1) conflicts.push(code);
        });
        return { exact: exact, byNorm: byNorm, conflicts: conflicts };
    }

    /**
     * 在索引中查找考点代码：先精确，再忽略前导 0。
     * 返回 { name, names, via, conflict } 或 null。
     */
    function lookup(index, code) {
        const key = cellText(code);
        if (!key || !index) return null;
        if (index.exact.has(key)) {
            const names = Array.from(new Set(index.exact.get(key).filter(Boolean)));
            if (!names.length) return null;
            return { name: names[0], names: names, via: "exact", conflict: names.length > 1 };
        }
        const nk = normalizeCode(key);
        const rows = index.byNorm.get(nk);
        if (!rows || !rows.length) return null;
        const names = Array.from(new Set(rows.map(function (r) { return r.name; }).filter(Boolean)));
        if (!names.length) return null;
        return { name: names[0], names: names, via: "normalized", conflict: names.length > 1 };
    }

    /** 读取并索引 localStorage 中的两份映射。storage 参数便于测试注入。 */
    function loadMappings(storage) {
        const st = arguments.length > 0 ? storage : getDefaultStorage();
        const venueRead = readKey(st, STORAGE_KEYS.venue);
        const countyRead = readKey(st, STORAGE_KEYS.county);
        const venueRows = venueRead.rows.filter(function (r) { return isVenueCode(r.code); });
        const countyRows = countyRead.rows;
        const venueIndex = buildIndex(venueRows);
        const countyIndex = buildIndex(countyRows);
        const storageOk = !!st && venueRead.ok && countyRead.ok;
        const storageError = [venueRead.error, countyRead.error].filter(Boolean).join("；");
        const warnings = [];

        if (!st) {
            warnings.push({
                level: "warning",
                code: "STORAGE_UNAVAILABLE",
                title: "当前环境无法访问 localStorage，考点名称将回退到 2026 模板名称 / 未配置。请通过 " + RECOMMENDED_URL + " 打开本页，使页面与现有工具同源，才能读取最新 KV 映射。",
                count: 1,
                samples: []
            });
        } else if (!storageOk) {
            warnings.push({
                level: "warning",
                code: "STORAGE_UNAVAILABLE",
                title: "读取 localStorage 映射失败：" + (storageError || "未知原因") + "。请通过 " + RECOMMENDED_URL + " 打开本页后重试。",
                count: 1,
                samples: []
            });
        } else if (!venueRows.length) {
            warnings.push({
                level: "warning",
                code: "MAP_EMPTY",
                title: "localStorage 中未读取到考点代码映射（" + STORAGE_KEYS.venue + " 中的 04xxxx 条目）。请在与现有工具同源的地址打开（如 " + RECOMMENDED_URL + "），并确认映射中已包含考点代码；当前将使用 2026 模板名称兜底。",
                count: 1,
                samples: []
            });
        }

        if (venueRead.error && st) {
            warnings.push({
                level: "warning",
                code: "MAP_PARSE_ERROR",
                title: "考点代码映射（" + STORAGE_KEYS.venue + "）解析失败：" + venueRead.error,
                count: 1,
                samples: []
            });
        }
        if (countyRead.error && st) {
            warnings.push({
                level: "warning",
                code: "COUNTY_MAP_PARSE_ERROR",
                title: "县区映射（" + STORAGE_KEYS.county + "）解析失败：" + countyRead.error,
                count: 1,
                samples: []
            });
        }
        if (st && countyRead.ok && !countyRows.length) {
            warnings.push({
                level: "info",
                code: "COUNTY_MAP_EMPTY",
                title: "未读取到县区映射（" + STORAGE_KEYS.county + "），合计行名称使用内置默认（市本级、嘉善县、平湖市、海宁市、海盐县、桐乡市）。",
                count: 1,
                samples: []
            });
        }
        if (venueIndex.conflicts.length) {
            warnings.push({
                level: "warning",
                code: "VENUE_CODE_CONFLICT",
                title: "考点代码映射中同一考点代码对应多个名称，按首条生效：" + venueIndex.conflicts.slice(0, 10).join("、") + (venueIndex.conflicts.length > 10 ? " 等" : ""),
                count: venueIndex.conflicts.length,
                samples: venueIndex.conflicts.slice(0, 5)
            });
        }
        if (countyIndex.conflicts.length) {
            warnings.push({
                level: "warning",
                code: "COUNTY_CODE_CONFLICT",
                title: "县区映射中同一代码对应多个名称，按首条生效：" + countyIndex.conflicts.join("、"),
                count: countyIndex.conflicts.length,
                samples: []
            });
        }

        return {
            storageOk: storageOk,
            storageError: storageError,
            venueRows: venueRows,
            countyRows: countyRows,
            venueIndex: venueIndex,
            countyIndex: countyIndex,
            warnings: warnings,
            keys: STORAGE_KEYS
        };
    }

    function templateNameOf(code) {
        const key = cellText(code);
        if (!key) return "";
        return TEMPLATE_BY_CODE[key] || TEMPLATE_BY_NORM[normalizeCode(key)] || "";
    }

    /** 考点代码（来自各科 KD_xx）→ 名称；不参考 BMD 报名点列 */
    function resolveVenue(kd, maps) {
        const code = cellText(kd);
        const templateName = templateNameOf(code);
        const index = maps && maps.venueIndex;

        // 1 / 2. 考点代码：精确 → 忽略前导 0 一一匹配
        let hit = lookup(index, code);
        if (hit) {
            const base = hit.via === "exact" ? "考点代码精确匹配" : "忽略前导0匹配";
            return {
                code: code,
                name: hit.name,
                source: hit.via === "exact" ? "kd" : "kd-normalized",
                sourceLabel: base + (hit.conflict ? "（同码多名，按首条）" : ""),
                templateName: templateName,
                conflictNames: hit.conflict ? hit.names : []
            };
        }

        // 3. 2026 模板名称兜底（仅市本级 9 个考点）
        if (templateName) {
            return {
                code: code,
                name: templateName,
                source: "template",
                sourceLabel: "2026 模板兜底",
                templateName: templateName,
                conflictNames: []
            };
        }

        // 4. 未配置
        return {
            code: code,
            name: "未配置名称（" + code + "）",
            source: "missing",
            sourceLabel: "未配置",
            templateName: "",
            conflictNames: []
        };
    }

    function resolveCountyName(cc, maps) {
        const key = cellText(cc);
        if (maps && maps.countyIndex) {
            const hit = lookup(maps.countyIndex, key);
            if (hit && hit.name) return hit.name;
        }
        return CFG.COUNTY_FALLBACK_NAMES[key] || "未配置名称";
    }

    /**
     * 解析本次数据中出现的全部考点（只来自各科 KD_xx 列），并做“一一对应”检查。
     * 返回 { venues, byCode, countyNames, counts, diagnostics }
     */
    function resolveVenues(kds, maps) {
        const venues = Array.from(new Set((kds || []).map(cellText).filter(Boolean)))
            .sort()
            .map(function (kd) { return resolveVenue(kd, maps); });

        const byCode = new Map();
        venues.forEach(function (v) { byCode.set(v.code, v); });

        const countyNames = {};
        CFG.COUNTY_ORDER.forEach(function (cc) { countyNames[cc] = resolveCountyName(cc, maps); });

        const counts = { total: venues.length, kd: 0, kdNormalized: 0, template: 0, missing: 0, conflict: 0 };
        const diagnostics = [];

        venues.forEach(function (v) {
            if (counts[v.source] !== undefined) counts[v.source]++;
            else counts.missing++;
            if (v.conflictNames && v.conflictNames.length) {
                counts.conflict++;
                diagnostics.push({
                    level: "warning",
                    code: "VENUE_CONFLICT",
                    title: "考点 " + v.code + " 在映射中对应多个名称（" + v.conflictNames.join(" / ") + "），已按首条采用「" + v.name + "」",
                    count: 1,
                    samples: []
                });
            }
            if (v.source === "template") {
                diagnostics.push({
                    level: "warning",
                    code: "VENUE_VIA_TEMPLATE",
                    title: "考点 " + v.code + " 未在考点代码映射中找到，回退使用 2026 模板名称「" + v.name + "」；如名称有变化，请在该映射中补充该考点代码后点击“重新读取映射”。",
                    count: 1,
                    samples: []
                });
            } else if (v.source === "missing") {
                diagnostics.push({
                    level: "warning",
                    code: "VENUE_MISSING",
                    title: "考点 " + v.code + " 未配置名称，页面与导出中显示为「" + v.name + "」",
                    count: 1,
                    samples: []
                });
            }
        });

        // 一一对应检查：不同考点代码不应解析出同一个名称
        const nameGroups = new Map();
        venues.forEach(function (v) {
            if (v.source === "missing" || !v.name) return;
            if (!nameGroups.has(v.name)) nameGroups.set(v.name, []);
            nameGroups.get(v.name).push(v.code);
        });
        nameGroups.forEach(function (codes, name) {
            if (codes.length > 1) {
                diagnostics.push({
                    level: "warning",
                    code: "VENUE_NAME_SHARED",
                    title: "考点名称「" + name + "」同时对应多个考点代码：" + codes.join("、") + "，请核对映射是否一一对应",
                    count: codes.length,
                    samples: codes
                });
            }
        });

        return {
            venues: venues,
            byCode: byCode,
            countyNames: countyNames,
            counts: counts,
            diagnostics: diagnostics
        };
    }

    return {
        STORAGE_KEYS: STORAGE_KEYS,
        RECOMMENDED_URL: RECOMMENDED_URL,
        isVenueCode: isVenueCode,
        normalizeCode: normalizeCode,
        loadMappings: loadMappings,
        lookup: lookup,
        resolveVenue: resolveVenue,
        resolveCountyName: resolveCountyName,
        resolveVenues: resolveVenues
    };
});
