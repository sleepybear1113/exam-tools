/**
 * 考点考务数据（明细）处理模块。
 *
 * 输入：考点考务数据统计 Excel（.xls / .xlsx），表头含「考点号」「考点名称」及各科目人数列。
 * 输出：5 张表 —— 人数、考场数、尾数、人数（按县区）、考场数（按县区）。
 *
 * 规则要点：
 * 1. 地区编码截取考点号中间两位（043601 → 36），名称取自县区映射。
 * 2. 同一科目同时存在「学考」「选考」两列时，总量大的去掉后缀用裸科目名，小的保留后缀。
 * 3. 外语列只保留语种名（外语(英语) → 英语），无数据的语种整列剔除。
 * 4. 全 0 的科目列整列剔除。
 * 5. 考场数 = ceil(人数 / 30)；外语合计的考场数 = 各语种考场数之和；尾数 = 人数 % 30。
 *
 * 全部计算在浏览器本地完成，不发起任何网络请求。
 */
(function (global) {
    "use strict";

    var ROOM_SIZE = 30;

    var LANG_ORDER = ["英语", "俄语", "日语", "德语", "法语", "西班牙语"];

    // 与「高考及1月学选考报名数据统计」共用县区映射
    var STORAGE_COUNTY = "exam-data-statistics:county-map:v1";

    var DEFAULT_COUNTY = [
        {code: "36", name: "市本级"},
        {code: "38", name: "嘉善县"},
        {code: "39", name: "平湖市"},
        {code: "40", name: "海宁市"},
        {code: "41", name: "海盐县"},
        {code: "42", name: "桐乡市"}
    ];

    var SKIP_HEADERS = ["考点号", "考点代码", "考点名称", "地区", "县区", "序号", "外语合计", "合计", "总计"];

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

    function num(value) {
        if (value === null || value === undefined || value === "") return 0;
        if (typeof value === "number") return isFinite(value) ? value : 0;
        var s = String(value).replace(/[,，\s\u3000]/g, "");
        if (!s) return 0;
        var n = Number(s);
        return isFinite(n) ? n : 0;
    }

    function isBlankRow(row) {
        if (!row) return true;
        return row.every(function (cell) {
            return cell === "" || cell === null || cell === undefined;
        });
    }

    /**
     * 考点号中间两位即地区编码：043601 → 36，43601 → 36。
     */
    function countyCodeOf(ksh) {
        var digits = String(ksh === null || ksh === undefined ? "" : ksh).replace(/\D/g, "");
        if (digits.length < 4) return "";
        return digits.slice(-4, -2);
    }

    function formatKsh(value) {
        if (value === null || value === undefined || value === "") return "";
        if (typeof value === "number") {
            var s = String(Math.round(value));
            return s.length < 6 ? ("000000" + s).slice(-6) : s;
        }
        return rawText(value);
    }

    function normalizeCountyCode(code) {
        var digits = String(code === null || code === undefined ? "" : code).replace(/\D/g, "");
        if (!digits) return "";
        return digits.length < 2 ? ("0" + digits) : digits.slice(-2);
    }

    function ceilDiv(n, size) {
        return n > 0 ? Math.ceil(n / size) : 0;
    }

    /* ------------------------------------------------------------------ */
    /* 县区映射                                                            */
    /* ------------------------------------------------------------------ */

    function readStoredCounty() {
        try {
            var raw = global.localStorage.getItem(STORAGE_COUNTY);
            if (!raw) return null;
            var parsed = JSON.parse(raw);
            if (!Array.isArray(parsed)) return null;
            return parsed.map(function (row) {
                return {
                    code: String((row && row.code) !== undefined && row && row.code !== null ? row.code : "").trim(),
                    name: String((row && row.name) !== undefined && row && row.name !== null ? row.name : "").trim()
                };
            }).filter(function (row) {
                return !!row.code;
            });
        } catch (err) {
            return null;
        }
    }

    /**
     * 本地有配置就只用本地配置（与「报名数据统计」语义一致，删掉的行不会复活）；
     * 本地没有配置时才用内置默认。
     */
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
                if (!code) return;
                if (map.has(code)) return;
                map.set(code, {code: code, name: item.name || "未命名", from: "storage"});
            });
        }

        var rows = Array.from(map.values()).sort(function (a, b) {
            return a.code.localeCompare(b.code);
        });

        return {
            map: map,
            rows: rows,
            source: hasStored ? "storage" : "default",
            storedCount: hasStored ? map.size : 0
        };
    }

    /** 内置默认映射（可编辑副本） */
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

    /**
     * 写入本地配置（与「报名数据统计」共用 key，格式为 [{code, name}]）。
     * 过滤空编码 / 空名称并按编码去重（首条生效），返回实际落库的数组。
     */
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
            // localStorage 不可用时静默忽略，不影响生成表格
        }
        return out;
    }

    function resolveCountyName(county, code) {
        if (!code) return "未识别";
        var hit = county.map.get(code);
        if (hit && hit.name) return String(code) + String(hit.name);
        return "未配置(" + code + ")";
    }

    /* ------------------------------------------------------------------ */
    /* 表头识别                                                            */
    /* ------------------------------------------------------------------ */

    function classifyHeader(header) {
        var norm = text(header);
        if (!norm) return null;
        if (SKIP_HEADERS.indexOf(norm) !== -1) return {kind: "skip"};

        var stage = norm.match(/^(.+?)[（(](学考|选考)[）)]$/);
        if (stage) return {kind: "subject", base: stage[1], stage: stage[2]};

        var lang = norm.match(/^外语[（(](.+?)[）)]$/);
        if (lang) return {kind: "language", base: lang[1]};
        if (LANG_ORDER.indexOf(norm) !== -1) return {kind: "language", base: norm};

        return {kind: "subject", base: norm, stage: ""};
    }

    function findHeader(matrix) {
        var limit = Math.min(matrix.length, 20);
        for (var r = 0; r < limit; r++) {
            var cells = (matrix[r] || []).map(text);
            var hasNo = cells.some(function (c) {
                return c === "考点号" || c === "考点代码" || c.indexOf("考点号") === 0;
            });
            var hasName = cells.some(function (c) {
                return c.indexOf("考点名称") === 0 || c === "考点";
            });
            if (hasNo && hasName) return {rowIndex: r, cells: cells};
        }
        return null;
    }

    /* ------------------------------------------------------------------ */
    /* 解析                                                                */
    /* ------------------------------------------------------------------ */

    function parseSheet(matrix, county) {
        var header = findHeader(matrix);
        if (!header) {
            throw new Error("未找到表头行：文件前 20 行内需要有「考点号」「考点名称」两列。");
        }

        var headers = header.cells;
        var kshCol = -1;
        var nameCol = -1;

        headers.forEach(function (h, i) {
            if (kshCol < 0 && (h === "考点号" || h === "考点代码" || h.indexOf("考点号") === 0)) kshCol = i;
            else if (nameCol < 0 && (h.indexOf("考点名称") === 0 || h === "考点")) nameCol = i;
        });

        if (kshCol < 0) throw new Error("表头中缺少「考点号」列。");
        if (nameCol < 0) throw new Error("表头中缺少「考点名称」列。");

        /* 1. 收集数据行：遇到「合计 / 总计」行即视为块结束 */
        var dataRows = [];
        for (var r = header.rowIndex + 1; r < matrix.length; r++) {
            var row = matrix[r] || [];
            if (isBlankRow(row)) continue;
            var rowName = rawText(row[nameCol]);
            if (rowName === "合计" || rowName === "总计") break;
            var ksh = formatKsh(row[kshCol]);
            if (!ksh && !rowName) continue;
            dataRows.push({raw: row, ksh: ksh, name: rowName});
        }
        if (!dataRows.length) throw new Error("表头行之后没有读到数据行。");

        /* 2. 列分类：同名表头只取首次出现（导出的 xlsx 右侧还有一组地区汇总表头） */
        var subjectDefs = [];
        var langDefs = [];
        var seenHeaders = {};

        headers.forEach(function (h, i) {
            if (i === kshCol || i === nameCol) return;
            var cls = classifyHeader(h);
            if (!cls || cls.kind === "skip") return;
            var normalized = text(h);
            if (seenHeaders[normalized]) return;
            seenHeaders[normalized] = true;
            var def = {index: i, raw: rawText(h), total: 0};
            if (cls.kind === "language") {
                def.base = cls.base;
                langDefs.push(def);
            } else {
                def.base = cls.base;
                def.stage = cls.stage || "";
                subjectDefs.push(def);
            }
        });

        subjectDefs.forEach(function (def) {
            def.total = dataRows.reduce(function (sum, row) {
                return sum + num(row.raw[def.index]);
            }, 0);
        });
        langDefs.forEach(function (def) {
            def.total = dataRows.reduce(function (sum, row) {
                return sum + num(row.raw[def.index]);
            }, 0);
        });

        /* 同名科目一列带后缀、另一列不带（如本工具导出的 xlsx）时，按互补关系补全学段 */
        var baseGroups = new Map();
        subjectDefs.forEach(function (def) {
            if (!baseGroups.has(def.base)) baseGroups.set(def.base, []);
            baseGroups.get(def.base).push(def);
        });
        baseGroups.forEach(function (group) {
            if (group.length !== 2) return;
            var staged = group.filter(function (def) {
                return !!def.stage;
            });
            var plain = group.filter(function (def) {
                return !def.stage;
            });
            if (staged.length === 1 && plain.length === 1) {
                plain[0].stage = staged[0].stage === "学考" ? "选考" : "学考";
                plain[0].inferred = true;
            }
        });

        // 已推断出统一学段时，其余无后缀科目列一并继承（如导出的 xlsx 中历史/地理等只有选考列）
        var inferredStages = {};
        subjectDefs.forEach(function (def) {
            if (def.inferred) inferredStages[def.stage] = true;
        });
        var inferredKeys = Object.keys(inferredStages);
        if (inferredKeys.length === 1) {
            subjectDefs.forEach(function (def) {
                if (!def.stage) def.stage = inferredKeys[0];
            });
        }

        /* 3. 学考 / 选考 同名科目：总量大的一组用裸科目名，另一组保留后缀
              （样例文件中选考合计 75212 > 学考合计 47745，故选考列去掉后缀）        */
        var studyTotal = 0;
        var selectTotal = 0;
        subjectDefs.forEach(function (def) {
            if (def.stage === "学考") studyTotal += def.total;
            else if (def.stage === "选考") selectTotal += def.total;
        });

        var dominantStage = "";
        if (studyTotal > 0 || selectTotal > 0) {
            dominantStage = selectTotal > studyTotal ? "选考" : "学考";
        }

        subjectDefs.forEach(function (def) {
            var label = def.base;
            if (def.stage && dominantStage && def.stage !== dominantStage) {
                label = def.base + "(" + def.stage + ")";
            }
            def.label = label;
        });

        /* 4. 剔除全 0 列 */
        var droppedSubjects = [];
        var subjectCols = subjectDefs.filter(function (def) {
            if (def.total === 0) {
                droppedSubjects.push(def.raw);
                return false;
            }
            return true;
        });

        var droppedLangs = [];
        var langCols = langDefs.filter(function (def) {
            if (def.total === 0) {
                droppedLangs.push(def.raw);
                return false;
            }
            return true;
        });

        langCols.sort(function (a, b) {
            var ia = LANG_ORDER.indexOf(a.base);
            var ib = LANG_ORDER.indexOf(b.base);
            if (ia < 0) ia = 99;
            if (ib < 0) ib = 99;
            if (ia !== ib) return ia - ib;
            return a.base.localeCompare(b.base);
        });

        /* 5. 组装行 */
        function buildRow(source) {
            var values = {};
            subjectCols.forEach(function (def) {
                values["s" + def.index] = num(source.raw[def.index]);
            });
            langCols.forEach(function (def) {
                values["l" + def.index] = num(source.raw[def.index]);
            });
            var langTotal = 0;
            langCols.forEach(function (def) {
                langTotal += values["l" + def.index];
            });
            var code = countyCodeOf(source.ksh);
            return {
                ksh: source.ksh,
                areaCode: code,
                areaName: resolveCountyName(county, code),
                name: source.name,
                values: values,
                langTotal: langTotal
            };
        }

        var rows = dataRows.map(buildRow);

        /* 6. 列定义 */
        var columns = [
            {key: "ksh", label: "考点号", type: "text", width: 96},
            {key: "areaName", label: "地区", type: "text", width: 116},
            {key: "name", label: "考点名称", type: "text", width: 250}
        ];
        subjectCols.forEach(function (def) {
            columns.push({key: "s" + def.index, label: def.label, type: "number", width: 74});
        });
        langCols.forEach(function (def) {
            columns.push({key: "l" + def.index, label: def.base, type: "number", width: 72});
        });
        if (langCols.length) {
            columns.push({key: "langTotal", label: "外语合计", type: "number", width: 92});
        }

        /* 7. 合计行 */
        var totalValues = {};
        columns.forEach(function (col) {
            if (col.type !== "number") return;
            totalValues[col.key] = rows.reduce(function (sum, row) {
                return sum + (Number(row[col.key]) || 0);
            }, 0);
        });

        var totalRow = {
            ksh: "",
            areaCode: "",
            areaName: "",
            name: "合计",
            values: totalValues,
            langTotal: totalValues.langTotal || 0
        };
        // 用列 key 扁平存放，读取时优先取 values，其次取浅层字段
        columns.forEach(function (col) {
            if (col.type === "number") totalRow[col.key] = totalValues[col.key];
        });

        return {
            headerRowNumber: header.rowIndex + 1,
            kshCount: rows.length,
            columns: columns,
            subjectCols: subjectCols.map(function (d) {
                return {label: d.label, raw: d.raw, total: d.total};
            }),
            langCols: langCols.map(function (d) {
                return {label: d.base, raw: d.raw, total: d.total};
            }),
            dropped: droppedSubjects.concat(droppedLangs),
            rows: rows,
            totalRow: totalRow
        };
    }

    /* ------------------------------------------------------------------ */
    /* 派生：考场数 / 尾数 / 按县区汇总                                     */
    /* ------------------------------------------------------------------ */

    function flatten(row, columns, pick) {
        var out = {
            ksh: row.ksh,
            areaCode: row.areaCode,
            areaName: row.areaName,
            name: row.name
        };
        columns.forEach(function (col) {
            if (col.type !== "number") return;
            out[col.key] = pick(row, col);
        });
        return out;
    }

    function toRooms(rows, columns, langKeys) {
        return rows.map(function (row) {
            return flatten(row, columns, function (r, col) {
                if (col.key === "langTotal") {
                    var sum = 0;
                    langKeys.forEach(function (key) {
                        sum += ceilDiv(Number(r.values[key]) || 0, ROOM_SIZE);
                    });
                    return sum;
                }
                return ceilDiv(Number(r.values[col.key]) || 0, ROOM_SIZE);
            });
        });
    }

    function toTails(rows, columns) {
        return rows.map(function (row) {
            return flatten(row, columns, function (r, col) {
                var n = Number(r.values[col.key]) || 0;
                // 该科目无人数 → 留空；有人数时即使是正好排满也写 0
                if (n <= 0) return null;
                return n % ROOM_SIZE;
            });
        });
    }

    function aggregate(rows, columns) {
        var groups = new Map();
        rows.forEach(function (row) {
            var code = row.areaCode || "";
            if (!groups.has(code)) {
                groups.set(code, {
                    code: code,
                    name: row.areaName,
                    rows: []
                });
            }
            groups.get(code).rows.push(row);
        });

        var list = Array.from(groups.values()).sort(function (a, b) {
            return String(a.code).localeCompare(String(b.code));
        });

        var areaRows = list.map(function (group) {
            var out = {areaCode: group.code, areaName: group.name, name: group.name};
            columns.forEach(function (col) {
                if (col.type !== "number") return;
                out[col.key] = group.rows.reduce(function (sum, row) {
                    return sum + (Number(row[col.key]) || 0);
                }, 0);
            });
            return out;
        });

        var total = {areaCode: "", areaName: "总计", name: "总计"};
        columns.forEach(function (col) {
            if (col.type !== "number") return;
            total[col.key] = areaRows.reduce(function (sum, row) {
                return sum + (Number(row[col.key]) || 0);
            }, 0);
        });

        return {rows: areaRows, totalRow: total};
    }

    /**
     * 生成 5 张展示 / 导出用的表。
     */
    function buildTables(parsed) {
        var columns = parsed.columns;

        // 语言列的 key 直接从 columns 取，避免排序后错位
        var langKeys = columns.filter(function (col) {
            return col.key.indexOf("l") === 0 && col.type === "number";
        }).map(function (col) {
            return col.key;
        });

        var tailColumns = columns.filter(function (col) {
            return col.key !== "langTotal";
        });
        var areaColumns = [{key: "areaName", label: "地区", type: "text", width: 132}].concat(
            columns.filter(function (col) {
                return col.key !== "ksh" && col.key !== "areaName" && col.key !== "name";
            })
        );

        /* 整行科目数据全为 0 / 空 的考点不参与展示与导出；
           其值为 0，剔除后合计与地区归集结果不变 */
        function hasAnyValue(row) {
            for (var i = 0; i < columns.length; i++) {
                var col = columns[i];
                if (col.type !== "number" || col.key === "langTotal") continue;
                if ((Number(row.values[col.key]) || 0) > 0) return true;
            }
            return (Number(row.langTotal) || 0) > 0;
        }

        var displayRows = parsed.rows.filter(hasAnyValue);
        var hiddenCount = parsed.rows.length - displayRows.length;

        var peopleRows = displayRows.map(function (row) {
            return flatten(row, columns, function (r, col) {
                if (col.key === "langTotal") return r.langTotal;
                return Number(r.values[col.key]) || 0;
            });
        });
        var roomRows = toRooms(displayRows, columns, langKeys);
        var tailRows = toTails(displayRows, tailColumns);

        function sumRows(rows, cols, label) {
            var total = {ksh: "", areaCode: "", areaName: "", name: label};
            cols.forEach(function (col) {
                if (col.type !== "number") return;
                total[col.key] = rows.reduce(function (sum, row) {
                    return sum + (Number(row[col.key]) || 0);
                }, 0);
            });
            return total;
        }

        var peopleByArea = aggregate(peopleRows, areaColumns);
        var roomsByArea = aggregate(roomRows, areaColumns);

        var hideHint = hiddenCount
            ? "；已隐藏 " + hiddenCount + " 个科目全为空的考点"
            : "";

        return [
            {
                key: "people",
                title: "① 人数",
                hint: "各考点各科目（含外语语种）报名人数，末行为合计；0 值单元格留空" + hideHint + "。",
                columns: columns,
                rows: peopleRows,
                hiddenRows: hiddenCount,
                totalRow: sumRows(peopleRows, columns, "合计"),
                blankZero: true
            },
            {
                key: "rooms",
                title: "② 考场数",
                hint: "每考场 " + ROOM_SIZE + " 人，考场数 = 人数 ÷ " + ROOM_SIZE + " 向上取整；外语合计的考场数为各语种考场数之和" + hideHint + "。",
                columns: columns,
                rows: roomRows,
                hiddenRows: hiddenCount,
                totalRow: sumRows(roomRows, columns, "合计"),
                blankZero: true
            },
            {
                key: "tails",
                title: "③ 尾数",
                hint: "末场人数 = 人数 ÷ " + ROOM_SIZE + " 的余数；该科目无人时留空，有人且正好排满时写 0" + hideHint + "。",
                columns: tailColumns,
                rows: tailRows,
                hiddenRows: hiddenCount,
                totalRow: null,
                blankZero: false
            },
            {
                key: "peopleArea",
                title: "④ 人数（按县区）",
                hint: "按考点号中间两位归集到县区，0 值单元格留空，末行为总计。",
                columns: areaColumns,
                rows: peopleByArea.rows,
                totalRow: peopleByArea.totalRow,
                blankZero: true
            },
            {
                key: "roomsArea",
                title: "⑤ 考场数（按县区）",
                hint: "县区考场数为辖区内各考点考场数之和，0 值单元格留空，末行为总计。",
                columns: areaColumns,
                rows: roomsByArea.rows,
                totalRow: roomsByArea.totalRow,
                blankZero: true
            }
        ];
    }

    /* ------------------------------------------------------------------ */
    /* 读取工作簿                                                          */
    /* ------------------------------------------------------------------ */

    function readWorkbook(file) {
        return new Promise(function (resolve, reject) {
            if (!file) {
                reject(new Error("未选择文件"));
                return;
            }
            if (typeof XLSX === "undefined") {
                reject(new Error("SheetJS 未加载，请检查 lib/sheetjs 依赖是否可用"));
                return;
            }
            var bufferPromise;
            try {
                bufferPromise = file.arrayBuffer();
            } catch (err) {
                reject(new Error("当前浏览器不支持读取本地文件，请使用最新版 Chrome 或 Edge"));
                return;
            }
            bufferPromise.then(function (buffer) {
                var workbook;
                try {
                    workbook = XLSX.read(buffer, {type: "array", cellDates: false});
                } catch (err) {
                    reject(new Error("文件解析失败，可能不是有效的 Excel 文件（" + (err && err.message ? err.message : "未知原因") + "）"));
                    return;
                }
                var sheetNames = (workbook && workbook.SheetNames) || [];
                if (!sheetNames.length) {
                    reject(new Error("文件中没有可读取的工作表"));
                    return;
                }
                resolve({workbook: workbook, sheetNames: sheetNames});
            }).catch(function () {
                reject(new Error("文件读取失败，请重新选择文件"));
            });
        });
    }

    function sheetToMatrix(workbook, sheetName) {
        var sheet = workbook.Sheets[sheetName];
        if (!sheet) return [];
        return XLSX.utils.sheet_to_json(sheet, {
            header: 1,
            defval: "",
            raw: true,
            blankrows: true
        });
    }

    /**
     * 在多个工作表中找到第一个能解析出结果的表。
     */
    function parseWorkbook(workbook, county) {
        var lastError = null;
        for (var i = 0; i < workbook.SheetNames.length; i++) {
            var sheetName = workbook.SheetNames[i];
            try {
                var matrix = sheetToMatrix(workbook, sheetName);
                var parsed = parseSheet(matrix, county);
                parsed.sheetName = sheetName;
                return parsed;
            } catch (err) {
                lastError = err;
            }
        }
        throw lastError || new Error("没有可用的工作表");
    }

    /* ------------------------------------------------------------------ */
    /* 导出                                                                */
    /* ------------------------------------------------------------------ */

    function cellValue(row, col, blankZero) {
        var value = row ? row[col.key] : "";
        if (col.type === "number") {
            if (value === null || value === undefined || value === "") return "";
            var n = Number(value);
            if (isNaN(n)) return "";
            if (blankZero && n === 0) return "";
            return n;
        }
        return value === null || value === undefined ? "" : String(value);
    }

    function tableToAoa(table) {
        var aoa = [table.columns.map(function (col) {
            return col.label;
        })];
        table.rows.forEach(function (row) {
            aoa.push(table.columns.map(function (col) {
                return cellValue(row, col, table.blankZero);
            }));
        });
        if (table.totalRow) {
            aoa.push(table.columns.map(function (col) {
                return cellValue(table.totalRow, col, table.blankZero);
            }));
        }
        return aoa;
    }

    /* 单 sheet 导出：纵向 3 块（人数 / 考场数 / 尾数）+ 右侧 2 张县区汇总，全表细边框 */

    var EXPORT_FONT = "宋体";
    var EXPORT_BORDER_COLOR = "FF9AA4B2";

    function thinBorder() {
        var line = {style: "thin", color: {argb: EXPORT_BORDER_COLOR}};
        return {top: line, left: line, bottom: line, right: line};
    }

    /** 从导入文件名里推出标题前缀，例如「2027年1月学选考」 */
    function titlePrefix(fileName) {
        var base = String(fileName || "").replace(/\.(xlsx|xls)$/i, "");
        var m = base.match(/^(\d{4}年\d{1,2}月)([^\-_\d]*)/);
        if (m) {
            var tail = String(m[2] || "").replace(/考点考务.*$/, "").replace(/考点.*$/, "");
            if (tail) return m[1] + tail;
            return m[1];
        }
        return "学选考";
    }

    function exportColumnWidth(col) {
        if (col.key === "ksh") return 10;   // 注意：ExcelJS 默认宽 9，等于默认值会被省略
        if (col.key === "areaName") return 12;
        if (col.key === "name") return 26;
        if (col.key === "langTotal") return 12;
        return 10.5;
    }

    /** blankZero 为真时 0 值不写入；尾数表传 false，正好排满的 0 要保留 */
    function exportCell(row, col, blankZero) {
        var raw = row ? row[col.key] : "";
        if (col.type === "number") {
            if (raw === null || raw === undefined || raw === "") return null;
            var n = Number(raw);
            if (!isFinite(n)) return null;
            if (blankZero && n === 0) return null;
            return n;
        }
        if (raw === null || raw === undefined) return null;
        var text = String(raw);
        return text === "" ? null : text;
    }

    function buildExportBook(tables, fileName) {
        var ExcelJS = (typeof window !== "undefined" && window.ExcelJS) || null;
        if (!ExcelJS) throw new Error("未加载 ExcelJS 库，无法写出带边框的 xlsx");

        var people = tables[0];
        var rooms = tables[1];
        var tails = tables[2];
        var areaTables = [tables[3], tables[4]];

        var mainCols = people.columns;
        var sideColStart = mainCols.length + 2;      // 中间留一列窄空隙，与样例一致
        var prefix = titlePrefix(fileName);

        var wb = new ExcelJS.Workbook();
        wb.creator = "考点考务数据统计工具";

        var ws = wb.addWorksheet("考点考务", {
            views: [{state: "frozen", xSplit: 3, ySplit: 0}]
        });

        var blocks = [
            {title: prefix + "考试人数", table: people, withTotal: true},
            {title: prefix + "考场数", table: rooms, withTotal: true},
            {title: prefix + "考场尾数", table: tails, withTotal: false}
        ];

        var cursor = 1;
        var headerRows = [];

        blocks.forEach(function (block, bi) {
            var cols = block.table.columns;

            ws.getCell(cursor, 1).value = block.title;
            ws.getRow(cursor).height = 24;
            cursor += 1;

            var headerRow = cursor;
            headerRows.push(headerRow);
            cols.forEach(function (col, ci) {
                ws.getCell(headerRow, ci + 1).value = col.label;
            });
            ws.getRow(headerRow).height = 32;
            cursor += 1;

            var firstData = cursor;
            block.table.rows.forEach(function (row) {
                cols.forEach(function (col, ci) {
                    ws.getCell(cursor, ci + 1).value = exportCell(row, col, block.table.blankZero);
                });
                ws.getRow(cursor).height = 18;
                cursor += 1;
            });

            var totalRow = 0;
            if (block.withTotal && block.table.totalRow) {
                totalRow = cursor;
                cols.forEach(function (col, ci) {
                    ws.getCell(cursor, ci + 1).value = exportCell(block.table.totalRow, col, block.table.blankZero);
                });
                ws.getRow(cursor).height = 20;
                cursor += 1;
            }

            block.layout = {
                headerRow: headerRow,
                firstData: firstData,
                lastRow: cursor - 1,
                totalRow: totalRow,
                colCount: cols.length
            };

            if (bi < blocks.length - 1) {
                ws.getRow(cursor).height = 9;
                cursor += 1;
            }
        });

        /* 右侧两张县区汇总：分别与第一、二块的表头行对齐 */
        areaTables.forEach(function (table, ai) {
            var cols = table.columns;
            var headerRow = headerRows[ai] || headerRows[0];
            var r = headerRow;

            cols.forEach(function (col, ci) {
                ws.getCell(r, sideColStart + ci).value = col.label;
            });
            ws.getRow(r).height = 32;
            r += 1;

            var firstData = r;
            table.rows.forEach(function (row) {
                cols.forEach(function (col, ci) {
                    ws.getCell(r, sideColStart + ci).value = exportCell(row, col, table.blankZero);
                });
                ws.getRow(r).height = 18;
                r += 1;
            });

            var totalRow = 0;
            if (table.totalRow) {
                totalRow = r;
                cols.forEach(function (col, ci) {
                    ws.getCell(r, sideColStart + ci).value = exportCell(table.totalRow, col, table.blankZero);
                });
                ws.getRow(r).height = 20;
                r += 1;
            }

            table.layout = {headerRow: headerRow, firstData: firstData, lastRow: r - 1, totalRow: totalRow, colCount: cols.length};
        });

        /* 列宽 */
        mainCols.forEach(function (col, ci) {
            ws.getColumn(ci + 1).width = exportColumnWidth(col);
        });
        ws.getColumn(mainCols.length + 1).width = 2;
        var sideCols = areaTables[0].columns;
        sideCols.forEach(function (col, ci) {
            ws.getColumn(sideColStart + ci).width = exportColumnWidth(col);
        });

        /* 样式：标题、表头、数据、合计 */
        function styleHeaderRow(row, colCount, offset) {
            offset = offset || 0;
            for (var ci = 1; ci <= colCount; ci++) {
                var cell = ws.getCell(row, offset + ci);
                cell.font = {name: EXPORT_FONT, size: 10.5, bold: true};
                cell.alignment = {horizontal: "center", vertical: "middle", wrapText: true};
                cell.fill = {type: "pattern", pattern: "solid", fgColor: {argb: "FFF1F5F9"}};
                cell.border = thinBorder();
            }
        }

        function styleBodyRows(layout, cols, hOffset) {
            for (var r = layout.firstData; r <= layout.lastRow; r++) {
                var isTotal = layout.totalRow && r === layout.totalRow;
                for (var ci = 0; ci < cols.length; ci++) {
                    var col = cols[ci];
                    var cell = ws.getCell(r, hOffset + ci + 1);
                    cell.font = {name: EXPORT_FONT, size: 10.5, bold: !!isTotal};
                    cell.border = thinBorder();
                    if (col.type === "number") {
                        cell.alignment = {horizontal: "center", vertical: "middle"};
                        cell.numFmt = "0";
                    } else if (col.key === "name") {
                        cell.alignment = {horizontal: "left", vertical: "middle"};
                    } else {
                        cell.alignment = {horizontal: "center", vertical: "middle"};
                    }
                    if (isTotal) {
                        cell.fill = {type: "pattern", pattern: "solid", fgColor: {argb: "FFF8FAFC"}};
                    }
                }
            }
        }

        blocks.forEach(function (block) {
            var titleCell = ws.getCell(block.layout.headerRow - 1, 1);
            titleCell.font = {name: EXPORT_FONT, size: 12, bold: true};
            titleCell.alignment = {horizontal: "left", vertical: "middle"};
            styleHeaderRow(block.layout.headerRow, block.layout.colCount);
            styleBodyRows(block.layout, block.table.columns, 0);
        });

        areaTables.forEach(function (table) {
            styleHeaderRow(table.layout.headerRow, table.layout.colCount, sideColStart - 1);
            styleBodyRows(table.layout, table.columns, sideColStart - 1);
        });

        return wb;
    }

    function downloadBuffer(buffer, name) {
        var blob = new Blob([buffer], {type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"});
        var url = URL.createObjectURL(blob);
        var a = document.createElement("a");
        a.href = url;
        a.download = name;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        setTimeout(function () {
            URL.revokeObjectURL(url);
        }, 4000);
    }

    function exportTables(tables, fileName) {
        var base = String(fileName || "考点考务数据统计").replace(/\.(xlsx|xls)$/i, "");
        var name = base + ".xlsx";
        var wb;
        try {
            wb = buildExportBook(tables, fileName);
        } catch (err) {
            return Promise.reject(err);
        }
        return wb.xlsx.writeBuffer().then(function (buffer) {
            downloadBuffer(buffer, name);
            return name;
        });
    }

    global.KwDetail = {
        ROOM_SIZE: ROOM_SIZE,
        STORAGE_COUNTY: STORAGE_COUNTY,
        buildCountyMap: buildCountyMap,
        loadCountyRows: loadCountyRows,
        saveCountyRows: saveCountyRows,
        defaultCountyRows: defaultCountyRows,
        readWorkbook: readWorkbook,
        parseWorkbook: parseWorkbook,
        buildTables: buildTables,
        exportTables: exportTables,
        buildExportBook: buildExportBook,
        titlePrefix: titlePrefix,
        tableToAoa: tableToAoa,
        countyCodeOf: countyCodeOf,
        resolveCountyName: resolveCountyName
    };
})(window);
