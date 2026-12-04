/**
 * 页面交互：拖入 Excel → 解析 → 生成 5 张表 → 导出。
 * 所有业务数据仅在浏览器内存中处理，不上传任何服务器。
 */
(function () {
    "use strict";

    var D = window.KwDetail;
    var STORAGE_DENSITY = "kw-detail:density:v1";
    var saveTimer = null;
    var reapplyTimer = null;

    var DENSITIES = [
        {key: "compact", label: "紧凑"},
        {key: "standard", label: "标准"},
        {key: "loose", label: "宽松"}
    ];

    function formatSize(bytes) {
        var size = Number(bytes) || 0;
        if (size < 1024) return size + " B";
        if (size < 1024 * 1024) return (size / 1024).toFixed(1) + " KB";
        return (size / 1024 / 1024).toFixed(2) + " MB";
    }

    function readDensity() {
        try {
            var saved = window.localStorage.getItem(STORAGE_DENSITY);
            if (saved && DENSITIES.some(function (d) {
                return d.key === saved;
            })) return saved;
        } catch (err) {
            // 忽略
        }
        return "standard";
    }

    function writeDensity(value) {
        try {
            window.localStorage.setItem(STORAGE_DENSITY, value);
        } catch (err) {
            // 忽略
        }
    }

    var app = Vue.createApp({
        data: function () {
            return {
                status: "idle",
                fileName: "",
                fileSize: 0,
                errorMessage: "",
                dragging: false,
                busy: false,
                tables: [],
                parsed: null,
                lastFile: null,
                county: {rows: [], source: "default", storedCount: 0, map: null},
                countyRows: [],
                mapOpen: (function () {
                    try {
                        return !D.loadCountyRows().rows.length;
                    } catch (err) {
                        return true;
                    }
                })(),
                storageKey: D.STORAGE_COUNTY,
                countyFrom: "default",
                countyDupCodes: [],
                countySaveHint: "改动自动保存到本机",
                batchText: "",
                batchOpen: false,
                workbook: null,
                unmatchedCodes: [],
                density: readDensity(),
                densities: DENSITIES,
                toast: null,
                toastTimer: null
            };
        },

        computed: {
            ready: function () {
                return this.status === "ready" && this.tables.length > 0;
            },
            exportName: function () {
                var base = String(this.fileName || "考点考务数据统计").replace(/\.(xlsx|xls)$/i, "");
                return base + ".xlsx";
            },
            subjectLabels: function () {
                if (!this.parsed) return "";
                return this.parsed.subjectCols.map(function (col) {
                    return col.label;
                }).join("、");
            },
            langLabels: function () {
                if (!this.parsed) return "";
                return this.parsed.langCols.map(function (col) {
                    return col.label;
                }).join("、");
            },
            countySourceText: function () {
                if (this.countyFrom === "storage") {
                    return "与「报名数据统计」共用的本地配置（" + D.STORAGE_COUNTY + "），共 " + this.countyRows.length + " 条";
                }
                return "本地尚未配置，当前使用内置默认（可在此直接改，保存后两端共用）";
            },
            countySummaryText: function () {
                if (!this.countyRows.length) return "暂无映射，展开后可直接添加";
                var text = "已配置 " + this.countyRows.length + " 条";
                if (this.countyDupCodes.length) text += "（有重复编码）";
                return text;
            },
            countyValidCount: function () {
                return this.countyRows.filter(function (row) {
                    return String(row.code || "").trim() && String(row.name || "").trim();
                }).length;
            },
            summaryItems: function () {
                var parsed = this.parsed;
                if (!parsed) return [];
                var items = [
                    {label: "工作表", value: parsed.sheetName},
                    {label: "表头行", value: "第 " + parsed.headerRowNumber + " 行"},
                    {label: "考点数", value: parsed.kshCount + " 个"},
                    {label: "科目列", value: parsed.subjectCols.length + " 列"},
                    {label: "外语语种", value: parsed.langCols.filter(function (l) {
                        return l.label !== "外语合计";
                    }).length + " 种"},
                    {label: "文件大小", value: formatSize(this.fileSize)}
                ];
                return items;
            }
        },

        mounted: function () {
            this.reloadFromStorage();
        },

        methods: {
            /* ---------------- 县区映射（与报名数据统计共用） ---------------- */

            refreshCounty: function () {
                this.county = D.buildCountyMap();
                this.checkUnmatched();
            },

            reloadFromStorage: function () {
                var loaded = D.loadCountyRows();
                this.countyRows = loaded.rows;
                this.countyFrom = loaded.from;
                this.refreshDupCodes();
                this.refreshCounty();
                this.mapOpen = loaded.rows.length === 0;
                this.countySaveHint = loaded.from === "storage" ? "已读取本地配置" : "尚未保存，使用内置默认";
                if (this.workbook) this.reapplyMapping();
            },

            resetCountyRows: function () {
                this.countyRows = D.defaultCountyRows();
                this.countyFrom = "default";
                this.refreshDupCodes();
                this.persistCounty();
                this.reapplyMapping();
                this.showToast("已恢复内置默认映射并保存", "success");
            },

            addCountyRow: function () {
                this.countyRows.push({code: "", name: ""});
                this.countySaveHint = "编辑中…";
                this.$nextTick(function () {
                    var inputs = document.querySelectorAll(".mapping-table tbody tr:last-child input");
                    if (inputs.length) inputs[0].focus();
                });
            },

            removeCountyRow: function (index) {
                this.countyRows.splice(index, 1);
                if (!this.countyRows.length) this.mapOpen = true;
                this.countySaveHint = "编辑中…";
                this.schedulePersist();
                this.scheduleReapply();
            },

            onCountyInput: function () {
                this.countySaveHint = "编辑中…";
                this.schedulePersist();
                this.scheduleReapply();
            },

            refreshDupCodes: function () {
                var count = {};
                this.countyRows.forEach(function (row) {
                    var code = String(row.code || "").trim().replace(/[\s\u3000]/g, "");
                    if (!code) return;
                    count[code] = (count[code] || 0) + 1;
                });
                this.countyDupCodes = Object.keys(count).filter(function (code) {
                    return count[code] > 1;
                }).sort();
            },

            isDupCountyCode: function (code) {
                var key = String(code || "").trim().replace(/[\s\u3000]/g, "");
                return !!key && this.countyDupCodes.indexOf(key) !== -1;
            },

            schedulePersist: function () {
                var self = this;
                window.clearTimeout(saveTimer);
                saveTimer = window.setTimeout(function () {
                    self.persistCounty();
                }, 400);
            },

            persistCounty: function () {
                var saved = D.saveCountyRows(this.countyRows);
                this.refreshDupCodes();
                this.countyFrom = saved.length ? "storage" : "default";
                this.countySaveHint = "已保存 " + saved.length + " 条（仅存本机）";
                this.refreshCounty();
            },

            scheduleReapply: function () {
                var self = this;
                window.clearTimeout(reapplyTimer);
                reapplyTimer = window.setTimeout(function () {
                    self.reapplyMapping();
                }, 600);
            },

            /* 映射变化后重算表格：解析结果里的地区名是解析时写入的，需重新解析 */
            reapplyMapping: function () {
                if (!this.workbook || this.status !== "ready") return;
                var county = D.buildCountyMap();
                this.county = county;
                this.parsed = D.parseWorkbook(this.workbook, county);
                this.tables = D.buildTables(this.parsed);
                this.checkUnmatched();
            },

            importCountyBatch: function () {
                var text = String(this.batchText || "").trim();
                if (!text) {
                    this.showToast("请先粘贴映射内容", "warning");
                    return;
                }

                var parsed = [];
                try {
                    if (text.charAt(0) === "{" || text.charAt(0) === "[") {
                        var json = JSON.parse(text);
                        if (Array.isArray(json)) {
                            parsed = json.map(function (item) {
                                return {
                                    code: String(item.code !== undefined ? item.code : (item["编码"] || item["代码"] || "")),
                                    name: String(item.name !== undefined ? item.name : (item["名称"] || ""))
                                };
                            });
                        } else {
                            parsed = Object.keys(json).map(function (code) {
                                return {code: code, name: String(json[code])};
                            });
                        }
                    } else {
                        text.split(/\r?\n/).forEach(function (line) {
                            if (!line.trim()) return;
                            var cells = line.split("\t");
                            if (cells.length < 2) cells = line.split(/[,，]/);
                            if (cells.length < 2) {
                                var matched = line.match(/^(\S+)\s+(.+)$/);
                                cells = matched ? [matched[1], matched[2]] : [line];
                            }
                            var code = String(cells[0] || "").trim();
                            var name = cells.slice(1).join(" ").trim();
                            if (code) parsed.push({code: code, name: name});
                        });
                    }
                } catch (err) {
                    this.showToast("批量内容无法解析，请检查是否为两列文本或合法 JSON", "error");
                    return;
                }

                if (!parsed.length) {
                    this.showToast("没有解析到有效数据", "warning");
                    return;
                }

                var rows = this.countyRows;
                var added = 0;
                var updated = 0;
                parsed.forEach(function (item) {
                    var code = String(item.code || "").trim();
                    if (!code) return;
                    var existing = rows.filter(function (row) {
                        return String(row.code || "").trim() === code;
                    })[0];
                    if (existing) {
                        if (item.name) {
                            existing.name = item.name;
                            updated += 1;
                        }
                    } else {
                        rows.push({code: code, name: item.name});
                        added += 1;
                    }
                });

                this.batchText = "";
                this.persistCounty();
                this.reapplyMapping();
                this.showToast("导入完成：新增 " + added + " 条，更新 " + updated + " 条", "success");
            },

            checkUnmatched: function () {
                if (!this.parsed || !this.county.map) {
                    this.unmatchedCodes = [];
                    return;
                }
                var seen = {};
                var missing = {};
                this.parsed.rows.forEach(function (row) {
                    if (row.areaCode) seen[row.areaCode] = true;
                });
                var map = this.county.map;
                Object.keys(seen).forEach(function (code) {
                    if (!map.has(code)) missing[code] = true;
                });
                this.unmatchedCodes = Object.keys(missing).sort();
            },

            /* ---------------- 文件 ---------------- */

            pickFile: function () {
                this.$refs.fileInput.click();
            },

            onFileChange: function (event) {
                var file = event.target.files && event.target.files[0];
                if (file) this.loadFile(file);
                event.target.value = "";
            },

            onDrop: function (event) {
                this.dragging = false;
                var file = event.dataTransfer && event.dataTransfer.files && event.dataTransfer.files[0];
                if (file) this.loadFile(file);
            },

            onDragOver: function () {
                this.dragging = true;
            },

            onDragLeave: function () {
                this.dragging = false;
            },

            removeFile: function () {
                this.status = "idle";
                this.fileName = "";
                this.fileSize = 0;
                this.errorMessage = "";
                this.parsed = null;
                this.tables = [];
                this.workbook = null;
                this.unmatchedCodes = [];
            },

            loadFile: function (file) {
                var self = this;
                var name = String(file.name || "");
                if (!/\.(xlsx|xls)$/i.test(name)) {
                    this.status = "error";
                    this.fileName = name;
                    this.errorMessage = "只支持 .xls / .xlsx 文件";
                    this.parsed = null;
                    this.tables = [];
                    return;
                }

                this.status = "reading";
                this.busy = true;
                this.lastFile = file;
                this.fileName = name;
                this.fileSize = file.size || 0;
                this.errorMessage = "";

                D.readWorkbook(file).then(function (result) {
                    var county = window.KwDetail.buildCountyMap();
                    var parsed = D.parseWorkbook(result.workbook, county);
                    self.workbook = result.workbook;
                    self.county = county;
                    self.parsed = parsed;
                    self.tables = D.buildTables(parsed);
                    self.status = "ready";
                    self.checkUnmatched();
                    self.showToast("已生成 " + self.tables.length + " 张表", "success");
                }).catch(function (err) {
                    self.status = "error";
                    self.errorMessage = err && err.message ? err.message : "读取失败";
                    self.parsed = null;
                    self.tables = [];
                }).then(function () {
                    self.busy = false;
                });
            },

            /* ---------------- 显示 ---------------- */

            cellText: function (row, col, blankZero) {
                var value = row ? row[col.key] : "";
                if (col.type === "number") {
                    if (value === null || value === undefined || value === "") return "";
                    var n = Number(value);
                    if (isNaN(n)) return "";
                    if (blankZero && n === 0) return "";
                    return String(n);
                }
                return value === null || value === undefined ? "" : String(value);
            },

            cellClass: function (col) {
                if (col.key === "name") return "col-name";
                if (col.key === "ksh") return "col-ksh";
                if (col.key === "areaName") return "col-area";
                if (col.key === "langTotal") return "col-lang-total";
                return "";
            },

            isBlankCell: function (row, col, blankZero) {
                if (col.type !== "number") return false;
                var value = row ? row[col.key] : null;
                if (value === null || value === undefined || value === "") return true;
                return blankZero && (Number(value) || 0) === 0;
            },

            setDensity: function (key) {
                this.density = key;
                writeDensity(key);
            },

            /* ---------------- 导出 / 复制 ---------------- */

            exportExcel: function () {
                if (!this.ready) return;
                var self = this;
                var name = this.exportName;
                this.busy = true;
                Promise.resolve()
                    .then(function () {
                        return D.exportTables(self.tables, self.fileName);
                    })
                    .then(function () {
                        self.busy = false;
                        self.showToast("已导出 " + name + "（单个工作表）", "success");
                    })
                    .catch(function (err) {
                        self.busy = false;
                        self.showToast("导出失败：" + (err && err.message ? err.message : "未知原因"), "error");
                    });
            },

            copyTable: function (table) {
                var aoa = D.tableToAoa(table);
                var text = aoa.map(function (line) {
                    return line.map(function (cell) {
                        return cell === null || cell === undefined ? "" : String(cell);
                    }).join("\t");
                }).join("\n");

                var done = function () {
                    this.showToast("已复制「" + table.title + "」", "success");
                }.bind(this);

                if (navigator.clipboard && navigator.clipboard.writeText) {
                    navigator.clipboard.writeText(text).then(done).catch(function () {
                        this.fallbackCopy(text);
                    }.bind(this));
                } else {
                    this.fallbackCopy(text);
                }
            },

            fallbackCopy: function (text) {
                var area = document.createElement("textarea");
                area.value = text;
                area.style.position = "fixed";
                area.style.opacity = "0";
                document.body.appendChild(area);
                area.select();
                try {
                    document.execCommand("copy");
                    this.showToast("已复制到剪贴板", "success");
                } catch (err) {
                    this.showToast("复制失败，请手动选择表格内容", "error");
                }
                document.body.removeChild(area);
            },

            showToast: function (message, type) {
                var self = this;
                this.toast = {message: message, type: type || "info"};
                window.clearTimeout(this.toastTimer);
                this.toastTimer = window.setTimeout(function () {
                    self.toast = null;
                }, 2600);
            }
        }
    });

    // 挂载并保留实例引用，便于本地调试
    window.__kwApp = app.mount("#app");
})();
