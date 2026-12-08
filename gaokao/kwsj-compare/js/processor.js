/**
 * 历年考务数据比对 —— 计算模块。
 *
 * 输入：两个年度的「考生考务数据」明细 Excel（全市），一人一行、48 列。
 * 输出：可直接粘贴的汇报话术（全市 + 各县区），以及用于核对的结构化指标。
 *
 * 口径（已确认）：
 * 1. 考生数 = 明细行数（BMXH 唯一）；学考/选考/外语按考生去重，三者互有重叠、不可相加。
 * 2. 地区 = 报名点 BMD 中间两位（63802 → 38），名称取自与另两个工具共享的县区映射。
 * 3. 考点数 = KD 去重；考场数 = KC 去重（每场 30 人，KC 全局唯一）。
 * 4. 科次 = 该考生所有非空 KD 的科目条数（含外语）。
 * 5. 年级：二 / 三 / 99（99 单列「社会考生」，使高二 + 高三 + 社会 = 考生总数）。
 *
 * 全部计算在浏览器本地完成，不发起任何网络请求。
 */
(function (global) {
    "use strict";

    var STORAGE_COUNTY = "exam-data-statistics:county-map:v1";

    var DEFAULT_COUNTY = [
        {code: "36", name: "市本级"},
        {code: "38", name: "嘉善县"},
        {code: "39", name: "平湖市"},
        {code: "40", name: "海宁市"},
        {code: "41", name: "海盐县"},
        {code: "42", name: "桐乡市"}
    ];

    // 科目组：每组固定 4 列 KD_xx / KC_xx / ZW_xx / KSZL_xx
    var SUBJECTS = ["YW", "SX", "YY", "ZZ", "LS", "DL", "WL", "HX", "SW", "JS"];

    var SUBJECT_LABELS = {
        YW: "语文", SX: "数学", YY: "外语", ZZ: "政治", LS: "历史",
        DL: "地理", WL: "物理", HX: "化学", SW: "生物", JS: "技术"
    };

    var NJ_MAP = {"二": "two", "三": "three", "99": "social"};

    /* ------------------------------------------------------------------ */
    /* 基础工具                                                            */
    /* ------------------------------------------------------------------ */

    function text(value) {
        if (value === null || value === undefined) return "";
        return String(value).replace(/[\s\u3000\uFEFF]+/g, "");
    }

    function rawText(value) {
        if (value === null || value === undefined) return "";
        return String(value).replace(/^[\s\u3000\uFEFF]+|[\s\u3000\uFEFF]+$/g, "");
    }

    /** 千分位数字，用于话术文本 */
    function formatNum(value) {
        var n = Math.round(Number(value) || 0);
        return String(n).replace(/\B(?=(\d{3})+(?!\d))/g, ",");
    }

    /** 「增加 1,234 人」/「减少 12 人」/「持平」，由调用方补「比去年」「较去年同期」 */
    function compareText(current, previous, unit) {
        var diff = (Number(current) || 0) - (Number(previous) || 0);
        if (diff === 0) return "持平";
        return (diff > 0 ? "增加" : "减少") + formatNum(Math.abs(diff)) + (unit || "");
    }

    /** 报名点代码 → 地区编码：63802 → 38 */
    function regionCodeOf(bmd) {
        var s = text(bmd);
        if (/^\d{5}$/.test(s)) return s.substr(1, 2);
        if (/^\d{4}$/.test(s)) return s.substr(0, 2);
        return "";
    }

    function normalizeCountyCode(code) {
        var digits = String(code === null || code === undefined ? "" : code).replace(/\D/g, "");
        if (!digits) return "";
        return digits.length < 2 ? ("0" + digits) : digits.slice(-2);
    }

    /* ------------------------------------------------------------------ */
    /* 县区映射（与报名数据统计、考点数据统计共用同一份本机配置）            */
    /* ------------------------------------------------------------------ */

    function readStoredCounty() {
        try {
            var raw = global.localStorage.getItem(STORAGE_COUNTY);
            if (!raw) return null;
            var parsed = JSON.parse(raw);
            if (!Array.isArray(parsed)) return null;
            return parsed.map(function (row) {
                return {
                    code: rawText(row && row.code),
                    name: rawText(row && row.name)
                };
            }).filter(function (row) {
                return !!row.code;
            });
        } catch (err) {
            return null;
        }
    }

    /** 本地有配置就只用本地配置，一条都没有才用内置默认 */
    function buildCountyMap() {
        var stored = readStoredCounty();
        var map = new Map();
        var hasStored = !!(stored && stored.length);

        if (!hasStored) {
            DEFAULT_COUNTY.forEach(function (item) {
                var code = normalizeCountyCode(item.code);
                map.set(code, {code: code, name: item.name, from: "default"});
            });
        } else {
            stored.forEach(function (item) {
                var code = normalizeCountyCode(item.code);
                if (!code || map.has(code)) return;
                map.set(code, {code: code, name: item.name || "未命名", from: "storage"});
            });
        }

        return {
            map: map,
            rows: Array.from(map.values()).sort(function (a, b) {
                return a.code.localeCompare(b.code);
            }),
            source: hasStored ? "storage" : "default"
        };
    }

    function defaultCountyRows() {
        return DEFAULT_COUNTY.map(function (item) {
            return {code: normalizeCountyCode(item.code), name: item.name};
        });
    }

    /** 页面初始化：优先本地配置，没有则用内置默认 */
    function loadCountyRows() {
        var stored = readStoredCounty();
        if (stored && stored.length) {
            return {
                rows: stored.map(function (row) {
                    return {code: normalizeCountyCode(row.code), name: row.name};
                }),
                from: "storage"
            };
        }
        return {rows: defaultCountyRows(), from: "default"};
    }

    function saveCountyRows(rows) {
        var seen = {};
        var out = [];
        (rows || []).forEach(function (row) {
            var code = normalizeCountyCode(row && row.code);
            var name = rawText(row && row.name);
            if (!code || !name || seen[code]) return;
            seen[code] = true;
            out.push({code: code, name: name});
        });
        out.sort(function (a, b) {
            return a.code.localeCompare(b.code);
        });
        try {
            global.localStorage.setItem(STORAGE_COUNTY, JSON.stringify(out));
        } catch (err) {
            // 存不下就算了，页面仍按内存中的映射工作
        }
        return out;
    }

    function countyNameOf(code, countyMap) {
        if (!code) return "未识别地区";
        var hit = countyMap && countyMap.map ? countyMap.map.get(code) : null;
        return hit ? hit.name : ("未配置(" + code + ")");
    }

    /* ------------------------------------------------------------------ */
    /* 读取与统计                                                          */
    /* ------------------------------------------------------------------ */

    /**
     * 读取工作簿。dense 模式实测比默认模式快 ~30%、内存少一半。
     * 首次 Sheet1 即数据表，表头在第 1 行。
     */
    function readWorkbook(file) {
        return new Promise(function (resolve, reject) {
            var reader = new FileReader();
            reader.onload = function (event) {
                try {
                    var buffer = new Uint8Array(event.target.result);
                    var workbook = XLSX.read(buffer, {type: "array", dense: true});
                    if (!workbook.SheetNames.length) {
                        reject(new Error("文件里没有工作表"));
                        return;
                    }
                    resolve({
                        workbook: workbook,
                        sheetName: workbook.SheetNames[0],
                        fileSize: file.size || 0,
                        fileName: file.name || ""
                    });
                } catch (err) {
                    reject(new Error("Excel 解析失败：" + (err && err.message ? err.message : "文件可能已损坏")));
                }
            };
            reader.onerror = function () {
                reject(new Error("文件读取失败，请重试"));
            };
            reader.readAsArrayBuffer(file);
        });
    }

    /** 在前 20 行里定位表头（含 BMXH 与 BMD） */
    function locateHeader(rows) {
        var limit = Math.min(rows.length, 20);
        for (var i = 0; i < limit; i++) {
            var cells = (rows[i] || []).map(function (cell) {
                return text(cell).toUpperCase();
            });
            if (cells.indexOf("BMXH") !== -1 && cells.indexOf("BMD") !== -1) {
                return {index: i, cols: cells};
            }
        }
        return null;
    }

    function newAcc() {
        return {
            people: 0,
            kc: 0,
            kcXk: 0,
            kcXx: 0,
            kcWy: 0,
            bySubject: {},
            xk: new Set(),
            xx: new Set(),
            wy: new Set(),
            kd: new Set(),
            rooms: new Set(),
            nj: {
                two: {people: 0, kc: 0},
                three: {people: 0, kc: 0},
                social: {people: 0, kc: 0}
            }
        };
    }

    function finalize(acc) {
        return {
            people: acc.people,
            kc: acc.kc,
            kcXk: acc.kcXk,
            kcXx: acc.kcXx,
            kcWy: acc.kcWy,
            bySubject: acc.bySubject,
            xk: acc.xk.size,
            xx: acc.xx.size,
            wy: acc.wy.size,
            kd: acc.kd.size,
            room: acc.rooms.size,
            nj: acc.nj
        };
    }

    /**
     * 一趟遍历算出全部指标。
     * 返回 {stats, areas, meta}：stats 为全市，areas 以地区编码为键。
     */
    function analyzeWorkbook(workbook, sheetName) {
        var sheet = workbook.Sheets[sheetName];
        if (!sheet) throw new Error("找不到工作表「" + sheetName + "」");

        var rows = XLSX.utils.sheet_to_json(sheet, {
            header: 1, defval: "", blankrows: false, raw: true
        });
        if (!rows.length) throw new Error("工作表是空的");

        var head = locateHeader(rows);
        if (!head) {
            throw new Error("表头不符合预期：在前 20 行里没找到 BMXH、BMD 列");
        }

        var cols = head.cols;
        var iBMXH = cols.indexOf("BMXH");
        var iBMD = cols.indexOf("BMD");
        var iNJ = cols.indexOf("NJ");
        var iWYYZ = cols.indexOf("WYYZ");
        var iKD = {};
        var iKC = {};
        var iKSZL = {};
        var missing = [];
        SUBJECTS.forEach(function (sub) {
            iKD[sub] = cols.indexOf("KD_" + sub);
            iKC[sub] = cols.indexOf("KC_" + sub);
            iKSZL[sub] = cols.indexOf("KSZL_" + sub);
        });
        if (cols.indexOf("KD_YY") === -1) missing.push("KD_YY");

        var total = newAcc();
        var areas = {};
        var unknownGrade = 0;
        var emptyRegionRows = 0;

        for (var r = head.index + 1; r < rows.length; r++) {
            var row = rows[r];
            if (!row || !row.length) continue;

            var id = text(row[iBMXH]) || ("row" + r);
            var region = regionCodeOf(row[iBMD]);
            if (!region) emptyRegionRows += 1;
            if (!areas[region]) areas[region] = newAcc();
            var areaAcc = areas[region];

            var gradeKey = NJ_MAP[text(row[iNJ])];
            if (!gradeKey) {
                gradeKey = "social";
                unknownGrade += 1;
            }

            total.people += 1;
            areaAcc.people += 1;
            total.nj[gradeKey].people += 1;
            areaAcc.nj[gradeKey].people += 1;

            if (iWYYZ !== -1 && Number(text(row[iWYYZ])) > 0) {
                total.wy.add(id);
                areaAcc.wy.add(id);
            }

            var subjectCount = 0;
            for (var s = 0; s < SUBJECTS.length; s++) {
                var sub = SUBJECTS[s];
                var kd = iKD[sub] === -1 ? "" : text(row[iKD[sub]]);
                var kc = iKC[sub] === -1 ? "" : text(row[iKC[sub]]);
                var kszl = iKSZL[sub] === -1 ? "" : text(row[iKSZL[sub]]);
                if (!kd && !kc) continue;

                subjectCount += 1;
                total.bySubject[sub] = (total.bySubject[sub] || 0) + 1;
                areaAcc.bySubject[sub] = (areaAcc.bySubject[sub] || 0) + 1;
                if (kd) {
                    total.kd.add(kd);
                    areaAcc.kd.add(kd);
                }
                if (kc) {
                    total.rooms.add(kc);
                    areaAcc.rooms.add(kc);
                }
                if (sub === "YY") {
                    total.kcWy += 1;
                    areaAcc.kcWy += 1;
                }
                if (kszl === "学考") {
                    total.xk.add(id);
                    areaAcc.xk.add(id);
                    total.kcXk += 1;
                    areaAcc.kcXk += 1;
                } else if (kszl === "选考") {
                    total.xx.add(id);
                    areaAcc.xx.add(id);
                    total.kcXx += 1;
                    areaAcc.kcXx += 1;
                }
            }
            // 有外语考场但 WYYZ 缺失时兜底
            if (iWYYZ === -1 && iKD.YY !== -1 && text(row[iKD.YY])) {
                total.wy.add(id);
                areaAcc.wy.add(id);
            }

            total.kc += subjectCount;
            areaAcc.kc += subjectCount;
            total.nj[gradeKey].kc += subjectCount;
            areaAcc.nj[gradeKey].kc += subjectCount;
        }

        var areaStats = {};
        Object.keys(areas).forEach(function (code) {
            areaStats[code] = finalize(areas[code]);
        });

        // 三类科次之和应等于总科次；差额说明有科目既非外语、KSZL 又不认识
        var kcUnclassified = total.kc - (total.kcXk + total.kcXx + total.kcWy);

        return {
            stats: finalize(total),
            areas: areaStats,
            meta: {
                sheetName: sheetName,
                headerRowNumber: head.index + 1,
                dataRows: rows.length - head.index - 1,
                emptyRegionRows: emptyRegionRows,
                unknownGrade: unknownGrade,
                kcUnclassified: kcUnclassified,
                missingColumns: missing
            }
        };
    }

    /* ------------------------------------------------------------------ */
    /* 报告                                                               */
    /* ------------------------------------------------------------------ */

    function makeSentences(block) {
        var cur = block.current;
        var prev = block.previous;
        var lines = [];

        lines.push(block.title + "考生" + formatNum(cur.people) + "人，比去年"
            + compareText(cur.people, prev.people, "人") + "；");
        lines.push("学考考生" + formatNum(cur.xk) + "人，较去年同期"
            + compareText(cur.xk, prev.xk, "人") + "；");
        lines.push("选考考生" + formatNum(cur.xx) + "人，较去年同期"
            + compareText(cur.xx, prev.xx, "人") + "；");
        lines.push("外语考生" + formatNum(cur.wy) + "人，较去年同期"
            + compareText(cur.wy, prev.wy, "人") + "。");

        lines.push((block.isCity ? "全市" : block.title) + "共报考" + formatNum(cur.kc) + "科次，比去年"
            + compareText(cur.kc, prev.kc, "科次") + "；");
        lines.push("其中学考" + formatNum(cur.kcXk) + "科次，较去年同期"
            + compareText(cur.kcXk, prev.kcXk, "科次") + "；");
        lines.push("选考" + formatNum(cur.kcXx) + "科次，较去年同期"
            + compareText(cur.kcXx, prev.kcXx, "科次") + "；");
        lines.push("外语" + formatNum(cur.kcWy) + "科次，较去年同期"
            + compareText(cur.kcWy, prev.kcWy, "科次") + "。");

        if (block.isCity) {
            lines.push("全市共设" + formatNum(block.regionCount) + "个考区"
                + formatNum(cur.kd) + "个考点，" + formatNum(cur.room) + "个考场。");
        } else {
            lines.push(block.title + "设" + formatNum(cur.kd) + "个考点，"
                + formatNum(cur.room) + "个考场。");
        }

        lines.push("其中，高二学段考生报名为" + formatNum(cur.nj.two.people) + "人，"
            + formatNum(cur.nj.two.kc) + "科次，比去年"
            + compareText(cur.nj.two.kc, prev.nj.two.kc, "科次") + "；");
        lines.push("高三学段考生报名为" + formatNum(cur.nj.three.people) + "人，"
            + formatNum(cur.nj.three.kc) + "科次，比去年"
            + compareText(cur.nj.three.kc, prev.nj.three.kc, "科次") + "；");
        lines.push("社会考生报名为" + formatNum(cur.nj.social.people) + "人，"
            + formatNum(cur.nj.social.kc) + "科次，比去年"
            + compareText(cur.nj.social.kc, prev.nj.social.kc, "科次") + "。");

        return lines;
    }

    function emptyStats() {
        return {
            people: 0, kc: 0, kcXk: 0, kcXx: 0, kcWy: 0, bySubject: {},
            xk: 0, xx: 0, wy: 0, kd: 0, room: 0,
            nj: {
                two: {people: 0, kc: 0},
                three: {people: 0, kc: 0},
                social: {people: 0, kc: 0}
            }
        };
    }

    /**
     * 生成报告：全市 + 各县区。
     * base / curr 为 analyzeWorkbook 的返回值，county 为 buildCountyMap()。
     */
    function buildReport(base, curr, county) {
        var baseAreas = base.areas || {};
        var currAreas = curr.areas || {};
        var codes = {};
        Object.keys(baseAreas).forEach(function (code) {
            codes[code] = true;
        });
        Object.keys(currAreas).forEach(function (code) {
            codes[code] = true;
        });

        var ordered = Object.keys(codes).sort(function (a, b) {
            if (!a) return 1;
            if (!b) return -1;
            return a.localeCompare(b);
        });

        var regionCount = ordered.filter(function (code) {
            return !!code;
        }).length;

        var cityBlock = {
            key: "city",
            title: "我市1月",
            name: "全市",
            isCity: true,
            regionCount: regionCount,
            current: curr.stats,
            previous: base.stats
        };
        cityBlock.sentences = makeSentences(cityBlock);

        var areaBlocks = ordered.map(function (code) {
            var name = countyNameOf(code, county);
            var cur = currAreas[code] || emptyStats();
            var prev = baseAreas[code] || emptyStats();
            var block = {
                key: "area-" + (code || "unknown"),
                code: code,
                title: name,
                name: name,
                isCity: false,
                current: cur,
                previous: prev
            };
            block.sentences = makeSentences(block);
            return block;
        });

        var warnings = [];
        if (curr.meta.emptyRegionRows) {
            warnings.push("本期有 " + curr.meta.emptyRegionRows + " 行报名点为空，已归入「未识别地区」");
        }
        if (base.meta.emptyRegionRows) {
            warnings.push("上期有 " + base.meta.emptyRegionRows + " 行报名点为空，已归入「未识别地区」");
        }
        if (curr.meta.missingColumns.length) {
            warnings.push("本期缺少列：" + curr.meta.missingColumns.join("、"));
        }
        var unknownCodes = ordered.filter(function (code) {
            return code && county && county.map && !county.map.has(code);
        });
        if (unknownCodes.length) {
            warnings.push("以下地区编码未配置名称：" + unknownCodes.join("、"));
        }
        if (curr.meta.kcUnclassified) {
            warnings.push("本期有 " + curr.meta.kcUnclassified + " 个科次未能归入学考/选考/外语，"
                + "三类科次之和会小于总科次");
        }

        var subjectRows = SUBJECTS.map(function (sub) {
            var now = (curr.stats.bySubject && curr.stats.bySubject[sub]) || 0;
            var before = (base.stats.bySubject && base.stats.bySubject[sub]) || 0;
            return {
                key: sub,
                name: SUBJECT_LABELS[sub] || sub,
                current: now,
                previous: before,
                diff: now - before,
                rate: before ? (now - before) / before : null
            };
        }).filter(function (row) {
            return row.current || row.previous;
        });

        return {
            regionCount: regionCount,
            city: cityBlock,
            areas: areaBlocks,
            subjectRows: subjectRows,
            warnings: warnings
        };
    }

    /** 复制用纯文本：每句一行 */
    function blockText(block) {
        return block.sentences.join("\n");
    }

    function reportText(report) {
        var blocks = [report.city].concat(report.areas);
        return blocks.map(blockText).join("\n\n");
    }

    /** 从文件名猜年份：取第一个 20xx */
    function guessYear(fileName) {
        var matched = String(fileName || "").match(/(20\d{2})/);
        return matched ? Number(matched[1]) : null;
    }

    global.KwsjCompare = {
        STORAGE_COUNTY: STORAGE_COUNTY,
        DEFAULT_COUNTY: DEFAULT_COUNTY,
        SUBJECTS: SUBJECTS,
        SUBJECT_LABELS: SUBJECT_LABELS,
        formatNum: formatNum,
        compareText: compareText,
        regionCodeOf: regionCodeOf,
        normalizeCountyCode: normalizeCountyCode,
        buildCountyMap: buildCountyMap,
        defaultCountyRows: defaultCountyRows,
        loadCountyRows: loadCountyRows,
        saveCountyRows: saveCountyRows,
        readWorkbook: readWorkbook,
        analyzeWorkbook: analyzeWorkbook,
        buildReport: buildReport,
        blockText: blockText,
        reportText: reportText,
        guessYear: guessYear
    };
})(typeof window !== "undefined" ? window : global);
