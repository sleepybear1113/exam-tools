/**
 * 考务数据统计：按 2026 模板的三张表口径，统计每个考点各科人数与试场数。
 *
 * 统计维度（只使用各科科目列与其对应的 KD_xx 考点列，不使用 BMD 报名点列）：
 *   - 逐科目列处理：每个科目读取自己的 KD_xx、KC_xx、KSZL_xx（如 WL → KD_WL / KC_WL / KSZL_WL）
 *   - 人数：该科 KD_xx 指向的考点下，KSZL_xx 匹配的考生去重人数（以 BMXH 为唯一标识）
 *   - 试场数：该科同一考点下实际编排的 KC_xx 去重数
 *   - 普通科目校验：试场数应等于 ceil(人数 / 30)
 *   - 外语校验：试场数应等于各语种（WYYZ）分别 ceil(人数 / 30) 之和
 *   - 表格结构：市本级 9 个考点逐行 + 市本级合计 + 5 个县区合计 + 全市合计
 */
(function (root, factory) {
    const api = factory(root);
    if (typeof module === "object" && module.exports) module.exports = api;
    root.XkStats = api;
})(typeof window !== "undefined" ? window : globalThis, function (root) {
    "use strict";

    const CFG = root.XkConfig;
    const VM = root.XkVenueMap;

    const ALLOWED_KSZL = { "": true, "学考": true, "选考": true, "高考": true };

    function cellText(v) {
        if (v === null || v === undefined) return "";
        return String(v).replace(/\u00a0/g, " ").trim();
    }

    function createIssue() {
        return { count: 0, samples: [] };
    }

    function addIssue(issue, sample) {
        issue.count++;
        if (sample && issue.samples.length < 5 && issue.samples.indexOf(sample) === -1) {
            issue.samples.push(sample);
        }
    }

    function roundRooms(n) {
        return Math.ceil(n / CFG.ROOM_SIZE);
    }

    /**
     * @param {Object} parsed  { header, dataRows }，由 ExcelReader.parseSheet 返回
     * @param {Object} maps    XkVenueMap.loadMappings() 的返回值
     */
    function analyze(parsed, maps) {
        const header = (parsed && parsed.header ? parsed.header : []).map(cellText);
        const idx = Object.create(null);
        header.forEach(function (h, i) {
            if (h && idx[h] === undefined) idx[h] = i;
        });

        const missingColumns = CFG.REQUIRED_COLUMNS.filter(function (c) { return idx[c] === undefined; });
        if (missingColumns.length) {
            return {
                ok: false,
                error: "缺少必要列：" + missingColumns.join("、") + "。请确认上传的是学选考考生考务数据文件。",
                missingColumns: missingColumns
            };
        }

        const rawRows = (parsed && parsed.dataRows) || [];
        if (!rawRows.length) {
            return { ok: false, error: "未读取到考生数据行，请确认工作表或表头行是否正确。", missingColumns: [] };
        }

        const subjectEntries = [];
        CFG.SCHEDULE.forEach(function (block) {
            CFG.flattenSubjects(block).forEach(function (s) { subjectEntries.push(s); });
        });

        const byKd = new Map();     // KD_xx 考点代码 -> Map(subjectKey -> { ids, rooms, langIds })
        const allKds = new Set();
        const seenBmxh = new Set();

        const issues = {
            emptyBmxh: createIssue(),
            duplicateBmxh: createIssue(),
            kszlNoKd: createIssue(),
            kdNoKszl: createIssue(),
            badKd: createIssue(),
            roomsMismatch: createIssue(),
            foreignMismatch: createIssue(),
            unknownCounty: createIssue(),
            subtotalMismatch: createIssue()
        };
        const invalidKszl = new Map(); // "COL=val" -> { col, value, count }
        const kszlDist = Object.create(null); // fieldKey -> Map(value -> count)
        const langDist = new Map();           // WYYZ code -> count（仅 KSZL_YY=高考）
        let totalRows = 0;

        for (let ri = 0; ri < rawRows.length; ri++) {
            const raw = rawRows[ri];
            if (!raw || !raw.some(function (v) { return cellText(v) !== ""; })) continue;
            totalRows++;
            const rowLabel = "第" + totalRows + "条数据";
            const get = function (col) {
                const i = idx[col];
                return i === undefined ? "" : cellText(raw[i]);
            };

            const bmxh = get("BMXH");
            const wyyz = get("WYYZ");

            if (!bmxh) {
                addIssue(issues.emptyBmxh, rowLabel + " BMXH 为空");
            } else if (seenBmxh.has(bmxh)) {
                addIssue(issues.duplicateBmxh, rowLabel + "：" + bmxh);
            } else {
                seenBmxh.add(bmxh);
            }

            const values = {};
            for (let fi = 0; fi < CFG.FIELD_DEFS.length; fi++) {
                const f = CFG.FIELD_DEFS[fi];
                const kd = get(f.kdCol);
                const kc = get(f.kcCol);
                const kszl = get(f.kszlCol);
                values[f.key] = { kd: kd, kc: kc, kszl: kszl };

                if (!kszlDist[f.key]) kszlDist[f.key] = new Map();
                kszlDist[f.key].set(kszl, (kszlDist[f.key].get(kszl) || 0) + 1);

                if (!ALLOWED_KSZL[kszl]) {
                    const key = f.kszlCol + "=" + kszl;
                    const rec = invalidKszl.get(key) || { col: f.kszlCol, value: kszl, count: 0 };
                    rec.count++;
                    invalidKszl.set(key, rec);
                }
                if (kszl && !kd) addIssue(issues.kszlNoKd, rowLabel + " " + f.kszlCol + "=" + kszl + " 但 " + f.kdCol + " 为空");
                if (kd && !kszl) addIssue(issues.kdNoKszl, rowLabel + " " + f.kdCol + "=" + kd + " 但 " + f.kszlCol + " 为空");
                if (kd && !/^\d{6}$/.test(kd)) addIssue(issues.badKd, rowLabel + " " + f.kdCol + "=" + kd);
                if (kd) allKds.add(kd);
            }

            if (values.yy.kszl === "高考") {
                const lang = wyyz || "0";
                langDist.set(lang, (langDist.get(lang) || 0) + 1);
            }

            if (!bmxh) continue;

            // 逐科目：只取该科自己的 KSZL_xx / KD_xx / KC_xx 归集到对应考点
            for (let si = 0; si < subjectEntries.length; si++) {
                const s = subjectEntries[si];
                const fv = values[s.fieldKey];
                if (!fv.kd || fv.kszl !== s.kszl) continue;

                let vm = byKd.get(fv.kd);
                if (!vm) {
                    vm = new Map();
                    byKd.set(fv.kd, vm);
                }
                let st = vm.get(s.key);
                if (!st) {
                    st = { ids: new Set(), rooms: new Set(), langIds: Object.create(null) };
                    vm.set(s.key, st);
                }
                st.ids.add(bmxh);
                if (fv.kc) st.rooms.add(fv.kc);
                if (s.isForeign) {
                    const lang = wyyz || "0";
                    if (!st.langIds[lang]) st.langIds[lang] = new Set();
                    st.langIds[lang].add(bmxh);
                }
            }
        }

        if (!totalRows) {
            return { ok: false, error: "未读取到有效考生数据行，请确认工作表与表头行是否正确。", missingColumns: [] };
        }

        const sortedKds = Array.from(allKds).sort();
        const validCounties = new Set(CFG.COUNTY_ORDER);
        sortedKds.forEach(function (kd) {
            const cc = kd.slice(2, 4);
            if (!validCounties.has(cc)) addIssue(issues.unknownCounty, kd + "（县区代码 " + cc + "）");
        });

        /* ---------- 逐考点 × 逐科计算人数 / 试场数并校验 ---------- */
        const stats = new Map();
        sortedKds.forEach(function (kd) {
            const vm = byKd.get(kd) || new Map();
            const out = {};
            subjectEntries.forEach(function (s) {
                const st = vm.get(s.key) || { ids: new Set(), rooms: new Set(), langIds: Object.create(null) };
                const count = st.ids.size;
                const rooms = st.rooms.size;
                const ceilRooms = roundRooms(count);
                let foreignCeil = null;
                let langDetail = null;

                if (s.isForeign) {
                    foreignCeil = 0;
                    langDetail = {};
                    Object.keys(st.langIds).forEach(function (lang) {
                        const n = st.langIds[lang].size;
                        langDetail[lang] = n;
                        foreignCeil += roundRooms(n);
                    });
                    if (foreignCeil !== rooms) {
                        addIssue(issues.foreignMismatch,
                            kd + " 外语：" + count + " 人、" + rooms + " 个试场，按语种分别编场应为 " + foreignCeil + " 个（" +
                            Object.keys(langDetail).sort().map(function (l) {
                                return (CFG.WYYZ_LABELS[l] || ("语种" + l)) + " " + langDetail[l] + " 人";
                            }).join("，") + "）");
                    }
                } else if (rooms !== ceilRooms) {
                    addIssue(issues.roomsMismatch,
                        kd + " " + s.name + "：" + count + " 人、" + rooms + " 个试场（应为 " + ceilRooms + " 个）");
                }

                out[s.key] = { count: count, rooms: rooms, ceilRooms: ceilRooms, foreignCeil: foreignCeil, langDetail: langDetail };
            });
            stats.set(kd, out);
        });

        /* ---------- 考点名称映射解析 ---------- */
        const venueReport = VM.resolveVenues(sortedKds, maps);
        const countyName = function (cc) {
            return (venueReport.countyNames && venueReport.countyNames[cc]) || CFG.COUNTY_FALLBACK_NAMES[cc] || "未配置名称";
        };

        const cityMeta = CFG.CITY_VENUES.map(function (v) {
            const found = venueReport.byCode.get(v.code);
            return { code: v.code, name: found ? found.name : v.templateName };
        });

        const cellOf = function (kd, subjectKey) {
            const st = stats.get(kd);
            const c = st ? st[subjectKey] : null;
            return c ? { count: c.count, rooms: c.rooms } : { count: 0, rooms: 0 };
        };

        /* ---------- 生成三张安排表 ---------- */
        const blocks = CFG.SCHEDULE.map(function (block) {
            const subjects = CFG.flattenSubjects(block);
            const periods = block.periods.map(function (p) {
                return { label: p.label, span: p.subjects.length };
            });

            const venueRows = cityMeta.map(function (v) {
                return {
                    type: "venue",
                    code: v.code,
                    name: v.name,
                    cells: subjects.map(function (s) { return cellOf(v.code, s.key); })
                };
            });

            const sumCells = function (kds) {
                return subjects.map(function (s) {
                    let count = 0;
                    let rooms = 0;
                    kds.forEach(function (kd) {
                        const c = cellOf(kd, s.key);
                        count += c.count;
                        rooms += c.rooms;
                    });
                    return { count: count, rooms: rooms };
                });
            };

            const cityCodes = CFG.CITY_VENUES.map(function (v) { return v.code; });
            const cityTotal = {
                type: "cityTotal",
                code: "36",
                name: countyName("36") + "合计",
                cells: sumCells(cityCodes)
            };

            const countyTotals = CFG.COUNTY_ORDER.filter(function (cc) { return cc !== "36"; }).map(function (cc) {
                return {
                    type: "countyTotal",
                    code: cc,
                    name: countyName(cc) + "合计",
                    cells: sumCells(sortedKds.filter(function (kd) { return kd.slice(2, 4) === cc; }))
                };
            });

            const allTotal = {
                type: "allTotal",
                code: "all",
                name: "全市合计",
                cells: sumCells(sortedKds)
            };

            // 小计校验：市本级逐考点之和 = 市本级合计；市本级 + 各县区合计 = 全市合计
            subjects.forEach(function (s, si) {
                const venueCount = venueRows.reduce(function (a, r) { return a + r.cells[si].count; }, 0);
                const venueRooms = venueRows.reduce(function (a, r) { return a + r.cells[si].rooms; }, 0);
                if (venueCount !== cityTotal.cells[si].count || venueRooms !== cityTotal.cells[si].rooms) {
                    addIssue(issues.subtotalMismatch,
                        block.sheetName + " " + s.headerText + "：市本级逐考点合计 " + venueCount + " 人/" + venueRooms + " 场 ≠ 市本级合计 " +
                        cityTotal.cells[si].count + " 人/" + cityTotal.cells[si].rooms + " 场");
                }
                const countyCount = countyTotals.reduce(function (a, r) { return a + r.cells[si].count; }, cityTotal.cells[si].count);
                const countyRooms = countyTotals.reduce(function (a, r) { return a + r.cells[si].rooms; }, cityTotal.cells[si].rooms);
                if (countyCount !== allTotal.cells[si].count || countyRooms !== allTotal.cells[si].rooms) {
                    addIssue(issues.subtotalMismatch,
                        block.sheetName + " " + s.headerText + "：市本级+县区合计 " + countyCount + " 人/" + countyRooms + " 场 ≠ 全市合计 " +
                        allTotal.cells[si].count + " 人/" + allTotal.cells[si].rooms + " 场");
                }
            });

            const rows = [].concat(venueRows, [cityTotal], countyTotals, [allTotal]);
            return {
                key: block.key,
                sheetName: block.sheetName,
                layout: block.layout,
                periods: periods,
                subjects: subjects,
                rows: rows,
                totalCells: allTotal.cells
            };
        });

        /* ---------- 校验项 → 诊断列表 ---------- */
        const diagnostics = [];

        if (invalidKszl.size) {
            const entries = Array.from(invalidKszl.values());
            diagnostics.push({
                level: "warning",
                code: "KSZL_UNKNOWN",
                title: "KSZL 列存在约定之外的取值：" + entries.map(function (e) { return e.col + "=" + JSON.stringify(e.value); }).join("、") + "（这些行对应科目不计入统计）",
                count: entries.reduce(function (a, e) { return a + e.count; }, 0),
                samples: []
            });
        }
        const pushIssue = function (issue, level, code, title) {
            if (!issue.count) return;
            diagnostics.push({ level: level, code: code, title: title, count: issue.count, samples: issue.samples.slice() });
        };

        pushIssue(issues.emptyBmxh, "warning", "BMXH_EMPTY", "BMXH 为空，相关行不参与统计");
        pushIssue(issues.duplicateBmxh, "warning", "BMXH_DUPLICATE", "BMXH 重复，同一考生仅计 1 人");
        pushIssue(issues.kszlNoKd, "warning", "KSZL_WITHOUT_KD", "KSZL 非空但 KD 为空，无法归属考点，不计入统计");
        pushIssue(issues.kdNoKszl, "warning", "KD_WITHOUT_KSZL", "KD 非空但 KSZL 为空，该行对应科目不计入统计");
        pushIssue(issues.badKd, "warning", "KD_FORMAT", "KD 不是 6 位数字");
        pushIssue(issues.roomsMismatch, "warning", "ROOMS_MISMATCH", "试场数 ≠ ceil(人数 / " + CFG.ROOM_SIZE + ")");
        pushIssue(issues.foreignMismatch, "warning", "FOREIGN_ROOMS_MISMATCH", "外语试场数 ≠ 各语种分别 ceil(人数 / " + CFG.ROOM_SIZE + ") 之和");
        pushIssue(issues.unknownCounty, "warning", "UNKNOWN_COUNTY", "考点所属县区不在县区列表（36/38/39/40/41/42）中，仅计入全市合计");
        pushIssue(issues.subtotalMismatch, "error", "SUBTOTAL_MISMATCH", "小计校验未通过，请检查考点归属与县区映射");

        (venueReport.diagnostics || []).forEach(function (d) { diagnostics.push(d); });
        (maps && maps.warnings ? maps.warnings : []).forEach(function (d) { diagnostics.push(d); });

        /* ---------- 取值分布 ---------- */
        const distributions = [];
        const kszlItems = [];
        CFG.FIELD_DEFS.forEach(function (f) {
            const m = kszlDist[f.key] || new Map();
            const values = Array.from(m.keys()).sort(function (a, b) { return String(a).localeCompare(String(b), "zh-CN"); });
            values.forEach(function (v) {
                kszlItems.push({ label: f.kszlCol + " · " + (v === "" ? "（空）" : v), count: m.get(v) });
            });
        });
        distributions.push({ group: "字段取值", title: "各科 KSZL 分布", items: kszlItems });

        const langItems = Array.from(langDist.entries())
            .sort(function (a, b) { return String(a[0]).localeCompare(String(b[0])); })
            .map(function (entry) {
                const code = String(entry[0]);
                return { label: "WYYZ " + code + " · " + (CFG.WYYZ_LABELS[code] || (code === "0" ? "未填" : "未知语种")), count: entry[1] };
            });
        distributions.push({ group: "外语", title: "高考外语语种分布", items: langItems });

        const summary = {
            dataRows: totalRows,
            examinees: seenBmxh.size,
            venueCount: sortedKds.length,
            venueCodes: sortedKds,
            sheets: blocks.map(function (b) {
                return {
                    key: b.key,
                    sheetName: b.sheetName,
                    totals: b.subjects.map(function (s, i) {
                        return { name: s.headerText, count: b.totalCells[i].count, rooms: b.totalCells[i].rooms };
                    })
                };
            }),
            mapping: venueReport.counts
        };

        return {
            ok: true,
            blocks: blocks,
            diagnostics: diagnostics,
            distributions: distributions,
            summary: summary,
            venueReport: venueReport
        };
    }

    return { analyze: analyze };
});
