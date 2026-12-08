/**
 * 页面交互：拖入两个年度的考务明细 → 解析 → 生成汇报话术 → 一键复制。
 * 所有业务数据仅在浏览器内存中处理，不上传任何服务器。
 */
(function () {
    "use strict";

    var D = window.KwsjCompare;
    var saveTimer = null;

    function formatSize(bytes) {
        var size = Number(bytes) || 0;
        if (size < 1024) return size + " B";
        if (size < 1024 * 1024) return (size / 1024).toFixed(1) + " KB";
        return (size / 1024 / 1024).toFixed(2) + " MB";
    }

    function emptySlot(key) {
        return {
            key: key,
            fileName: "",
            fileSize: 0,
            year: null,
            status: "empty", // empty | ready | error
            error: "",
            stats: null,
            areas: null,
            meta: null,
            elapsed: 0
        };
    }

    var app = Vue.createApp({
        data: function () {
            return {
                slots: {base: emptySlot("base"), curr: emptySlot("curr")},
                status: "idle", // idle | reading | ready | error
                progress: "",
                errorMessage: "",
                dragging: false,
                report: null,
                county: {rows: [], source: "default", map: null},
                countyRows: [],
                countyFrom: "default",
                countyDupCodes: [],
                countySaveHint: "改动自动保存到本机",
                mapOpen: false,
                detailOpen: false,
                kcOpen: false,
                storageKey: D.STORAGE_COUNTY,
                toast: null,
                toastTimer: null
            };
        },

        computed: {
            hasBoth: function () {
                return !!(this.slots.base.stats && this.slots.curr.stats);
            },
            ready: function () {
                return this.status === "ready" && !!this.report;
            },
            baseLabel: function () {
                return this.slots.base.year ? this.slots.base.year + " 年（上期）" : "上期 / 去年";
            },
            currLabel: function () {
                return this.slots.curr.year ? this.slots.curr.year + " 年（本期）" : "本期 / 今年";
            },
            baseInfo: function () {
                return this.slotInfo(this.slots.base);
            },
            currInfo: function () {
                return this.slotInfo(this.slots.curr);
            },
            headline: function () {
                if (!this.report) return "";
                var city = this.report.city;
                return "考生 " + D.formatNum(city.current.people) + " 人，比去年"
                    + D.compareText(city.current.people, city.previous.people, "人")
                    + "；考点 " + D.formatNum(city.current.kd) + " 个，考场 "
                    + D.formatNum(city.current.room) + " 个";
            },
            countySummaryText: function () {
                if (!this.countyRows.length) return "暂无映射，展开后可添加";
                var text = "已配置 " + this.countyRows.length + " 条";
                if (this.countyDupCodes.length) text += "（有重复编码）";
                return text;
            },
            detailRows: function () {
                if (!this.report) return [];
                var list = [this.report.city].concat(this.report.areas);
                return list.map(function (block) {
                    return {
                        name: block.isCity ? "全市" : block.name,
                        current: block.current,
                        previous: block.previous,
                        isCity: block.isCity
                    };
                });
            },
            kcRows: function () {
                if (!this.report) return [];
                var list = [this.report.city].concat(this.report.areas);
                return list.map(function (block) {
                    var prev = block.previous.kc;
                    return {
                        name: block.isCity ? "全市" : block.name,
                        isCity: block.isCity,
                        current: block.current,
                        previous: block.previous,
                        rate: prev ? (block.current.kc - prev) / prev : null
                    };
                });
            },
            kcRate: function () {
                if (!this.report) return null;
                var prev = this.report.city.previous.kc;
                return prev ? (this.report.city.current.kc - prev) / prev : null;
            }
        },

        mounted: function () {
            this.reloadCounty();
        },

        methods: {
            formatNum: function (value) {
                return D.formatNum(value);
            },

            slotInfo: function (slot) {
                if (!slot || slot.status === "empty") return "";
                if (slot.status === "error") return slot.error;
                var parts = [formatSize(slot.fileSize)];
                if (slot.stats) parts.push(D.formatNum(slot.stats.people) + " 行");
                if (slot.elapsed) parts.push((slot.elapsed / 1000).toFixed(1) + " 秒");
                return parts.join(" · ");
            },

            /* ---------------- 县区映射 ---------------- */

            reloadCounty: function () {
                var loaded = D.loadCountyRows();
                this.countyRows = loaded.rows;
                this.countyFrom = loaded.from;
                this.refreshDupCodes();
                this.county = D.buildCountyMap();
                this.countySaveHint = loaded.from === "storage" ? "已读取本地配置" : "尚未保存，使用内置默认";
                this.rebuild();
            },

            resetCountyRows: function () {
                this.countyRows = D.defaultCountyRows();
                this.countyFrom = "default";
                this.refreshDupCodes();
                this.persistCounty();
                this.rebuild();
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
            },

            onCountyInput: function () {
                this.countySaveHint = "编辑中…";
                this.schedulePersist();
            },

            refreshDupCodes: function () {
                var count = {};
                this.countyRows.forEach(function (row) {
                    var code = String(row.code || "").trim().replace(/\D/g, "");
                    if (!code) return;
                    count[code] = (count[code] || 0) + 1;
                });
                this.countyDupCodes = Object.keys(count).filter(function (code) {
                    return count[code] > 1;
                }).sort();
            },

            isDupCountyCode: function (code) {
                var key = String(code || "").trim().replace(/\D/g, "");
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
                this.county = D.buildCountyMap();
                this.rebuild();
            },

            /* ---------------- 文件 ---------------- */

            pickSlot: function (key) {
                var input = this.$refs[key === "base" ? "baseInput" : "currInput"];
                if (input && input.click) input.click();
            },

            onSlotChange: function (key, event) {
                var file = event.target.files && event.target.files[0];
                event.target.value = "";
                if (!file) return;
                this.setSlotFile(key, file);
            },

            onDrop: function (event) {
                this.dragging = false;
                var files = event.dataTransfer && event.dataTransfer.files;
                if (!files || !files.length) return;
                this.acceptFiles(Array.prototype.slice.call(files));
            },

            onDragOver: function () {
                this.dragging = true;
            },

            onDragLeave: function () {
                this.dragging = false;
            },

            acceptFiles: function (fileList) {
                var excel = fileList.filter(function (file) {
                    return /\.(xlsx|xls)$/i.test(String(file.name || ""));
                });
                if (!excel.length) {
                    this.showToast("只支持 .xls / .xlsx 文件", "error");
                    return;
                }
                excel = excel.slice(0, 2);

                if (excel.length === 1) {
                    var target = !this.slots.base.fileName ? "base"
                        : (!this.slots.curr.fileName ? "curr" : "curr");
                    this.setSlotFile(target, excel[0]);
                    return;
                }

                var ya = D.guessYear(excel[0].name);
                var yb = D.guessYear(excel[1].name);
                var first = excel[0];
                var second = excel[1];
                if (ya && yb && ya !== yb && ya > yb) {
                    first = excel[1];
                    second = excel[0];
                }
                this.slots.base = emptySlot("base");
                this.slots.curr = emptySlot("curr");
                this.startParse([
                    {slot: "base", file: first},
                    {slot: "curr", file: second}
                ]);
            },

            setSlotFile: function (key, file) {
                if (!/\.(xlsx|xls)$/i.test(String(file.name || ""))) {
                    this.showToast("只支持 .xls / .xlsx 文件", "error");
                    return;
                }
                this.slots[key] = emptySlot(key);
                this.startParse([{slot: key, file: file}]);
            },

            startParse: function (queue) {
                var self = this;
                this.status = "reading";
                this.errorMessage = "";
                this.report = null;

                var step = function (index) {
                    if (index >= queue.length) {
                        self.status = self.hasBoth ? "ready" : "idle";
                        self.progress = "";
                        self.rebuild();
                        return;
                    }
                    var item = queue[index];
                    var slot = self.slots[item.slot];
                    slot.fileName = item.file.name;
                    slot.fileSize = item.file.size || 0;
                    slot.year = D.guessYear(item.file.name);
                    slot.status = "ready";
                    self.progress = "正在解析" + (item.slot === "base" ? "上期" : "本期") + "文件："
                        + item.file.name + "（大文件约需 5–10 秒，请勿关闭页面）";

                    // 先让进度文案渲染出来，再做同步解析
                    window.setTimeout(function () {
                        var started = window.performance.now();
                        D.readWorkbook(item.file).then(function (result) {
                            var analyzed = D.analyzeWorkbook(result.workbook, result.sheetName);
                            result.workbook = null; // 尽早释放
                            slot.stats = analyzed.stats;
                            slot.areas = analyzed.areas;
                            slot.meta = analyzed.meta;
                            slot.elapsed = Math.round(window.performance.now() - started);
                            slot.status = "ready";
                            step(index + 1);
                        }).catch(function (err) {
                            slot.status = "error";
                            slot.error = err && err.message ? err.message : "解析失败";
                            self.status = "error";
                            self.errorMessage = slot.error;
                            self.progress = "";
                        });
                    }, 80);
                };

                step(0);
            },

            swapSlots: function () {
                var base = this.slots.base;
                this.slots.base = this.slots.curr;
                this.slots.curr = base;
                this.slots.base.key = "base";
                this.slots.curr.key = "curr";
                this.rebuild();
                this.showToast("已交换上期与本期", "success");
            },

            clearSlot: function (key) {
                this.slots[key] = emptySlot(key);
                if (!this.hasBoth) {
                    this.status = "idle";
                    this.report = null;
                }
                this.rebuild();
            },

            clearAll: function () {
                this.slots.base = emptySlot("base");
                this.slots.curr = emptySlot("curr");
                this.status = "idle";
                this.progress = "";
                this.errorMessage = "";
                this.report = null;
            },

            /** 两个文件都就绪后生成报告；映射改动也走这里（无需重新解析） */
            rebuild: function () {
                if (!this.hasBoth) {
                    if (this.status !== "reading" && this.status !== "error") this.report = null;
                    return;
                }
                var base = this.slots.base;
                var curr = this.slots.curr;
                if (!this.county || !this.county.map) this.county = D.buildCountyMap();
                this.report = D.buildReport(
                    {stats: base.stats, areas: base.areas, meta: base.meta},
                    {stats: curr.stats, areas: curr.areas, meta: curr.meta},
                    this.county
                );
                if (this.status !== "reading") this.status = "ready";
            },

            /* ---------------- 复制 ---------------- */

            copyText: function (text, hint) {
                var self = this;
                var done = function () {
                    self.showToast(hint || "已复制到剪贴板", "success");
                };
                if (navigator.clipboard && navigator.clipboard.writeText) {
                    navigator.clipboard.writeText(text).then(done).catch(function () {
                        self.fallbackCopy(text, hint);
                    });
                } else {
                    this.fallbackCopy(text, hint);
                }
            },

            fallbackCopy: function (text, hint) {
                var area = document.createElement("textarea");
                area.value = text;
                area.style.position = "fixed";
                area.style.opacity = "0";
                document.body.appendChild(area);
                area.select();
                try {
                    document.execCommand("copy");
                    this.showToast(hint || "已复制到剪贴板", "success");
                } catch (err) {
                    this.showToast("复制失败，请手动选中文本", "error");
                }
                document.body.removeChild(area);
            },

            copyBlock: function (block) {
                this.copyText(D.blockText(block), "已复制「" + (block.isCity ? "全市" : block.name) + "」段落");
            },

            copyAll: function () {
                if (!this.report) return;
                this.copyText(D.reportText(this.report), "已复制全部话术");
            },

            percentText: function (rate) {
                if (rate === null || rate === undefined || !isFinite(rate)) return "—";
                var value = rate * 100;
                return (value > 0 ? "+" : "") + value.toFixed(1) + "%";
            },

            copyKcArea: function () {
                var lines = [["地区", "总科次", "学考科次", "选考科次", "外语科次"].join("\t")];
                this.kcRows.forEach(function (row) {
                    lines.push([row.name, row.current.kc, row.current.kcXk,
                        row.current.kcXx, row.current.kcWy].join("\t"));
                });
                this.copyText(lines.join("\n"), "已复制地区科次表");
            },

            copyKcSubject: function () {
                var head = ["科目", this.slots.base.year || "上年", this.slots.curr.year || "本年", "增减", "增幅"];
                var lines = [head.join("\t")];
                this.report.subjectRows.forEach(function (row) {
                    lines.push([row.name, row.previous, row.current, row.diff,
                        row.rate === null ? "" : (row.rate * 100).toFixed(1) + "%"].join("\t"));
                });
                this.copyText(lines.join("\n"), "已复制科目科次表");
            },

            /* ---------------- 显示 ---------------- */

            deltaText: function (cur, prev, unit) {
                return D.compareText(cur, prev, unit);
            },

            deltaClass: function (cur, prev) {
                var diff = (Number(cur) || 0) - (Number(prev) || 0);
                if (diff === 0) return "is-flat";
                return diff > 0 ? "is-up" : "is-down";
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

    window.__kwsjApp = app.mount("#app");
})();
