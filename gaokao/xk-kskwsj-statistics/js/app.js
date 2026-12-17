/**
 * 页面交互：拖入/选择考务数据 Excel → 浏览器内解析与统计 → 渲染三张安排表 → 导出 3 个 Sheet。
 * 所有考生数据只在浏览器内存中处理，不上传服务器；localStorage 仅读取映射代码与名称。
 */
(function () {
    "use strict";

    const CFG = window.XkConfig;
    const ER = window.XkExcel;
    const VM = window.XkVenueMap;
    const Stats = window.XkStats;
    const Exporter = window.XkExporter;

    // 非响应式缓存：避免大工作簿被 Vue 代理
    let workbookCache = null;
    let dragDepth = 0;
    let requestToken = 0;
    let toastTimer = null;

    function createUploadState() {
        return {
            status: "idle",          // idle | reading | analyzing | ready | error
            fileName: "",
            fileSize: 0,
            errorMessage: "",
            candidates: [],
            sheetName: "",
            headerRowIndex: null,
            readMs: 0
        };
    }

    function nextPaint() {
        return new Promise(function (resolve) {
            const done = function () { setTimeout(resolve, 0); };
            if (typeof requestAnimationFrame === "function") requestAnimationFrame(done);
            else done();
        });
    }

    function delay(ms) {
        return new Promise(function (resolve) { setTimeout(resolve, ms); });
    }

    function formatSize(bytes) {
        const size = Number(bytes) || 0;
        if (size < 1024) return size + " B";
        if (size < 1024 * 1024) return (size / 1024).toFixed(1) + " KB";
        return (size / 1024 / 1024).toFixed(2) + " MB";
    }

    function friendlyError(err) {
        if (!err) return "未知错误";
        return err.message || String(err);
    }

    const SOURCE_TITLES = {
        "kd": "考点代码（04xxxx）在 localStorage 映射中精确匹配",
        "kd-normalized": "忽略考点代码前导 0 后与映射一一匹配（其余字符必须完全一致）",
        "template": "映射中未找到该考点代码，使用 2026 模板名称兜底",
        "missing": "映射与模板中均未找到，显示“未配置名称（代码）”"
    };

    const LEVEL_LABELS = { error: "错误", warning: "警告", info: "提示" };

    const app = Vue.createApp({
        data: function () {
            return {
                upload: createUploadState(),
                dragActive: false,
                meta: CFG.buildDefaultMeta(""),
                mappingInfo: { storageOk: true, storageError: "", venueCount: 0, countyCount: 0, loadedAt: "" },
                mapWarnings: [],
                result: null,
                venues: [],
                mappingCounts: { total: 0, kd: 0, kdNormalized: 0, template: 0, missing: 0, conflict: 0 },
                busy: false,
                busyText: "",
                busyProgress: "",
                statusText: "等待上传考务数据 Excel",
                toast: null
            };
        },

        computed: {
            isReady: function () {
                return this.upload.status === "ready" && !!this.result && this.result.ok;
            },
            isExporting: function () {
                return this.busy && this.busyText === "正在生成 Excel…";
            },
            displayBlocks: function () {
                if (!this.isReady) return [];
                const self = this;
                return this.result.blocks.map(function (b) {
                    return Object.assign({}, b, {
                        title: self.meta.title || "考点安排表",
                        dateLabel: (self.meta.dateLabels && self.meta.dateLabels[b.key]) || ""
                    });
                });
            },
            summary: function () {
                return this.result && this.result.ok ? this.result.summary : null;
            },
            uploadSummaryItems: function () {
                if (!this.summary) return [];
                return [
                    { label: "文件大小", value: formatSize(this.upload.fileSize) },
                    { label: "使用工作表", value: this.upload.sheetName },
                    { label: "数据行数", value: this.summary.dataRows.toLocaleString("zh-CN") + " 行" },
                    { label: "独立考生（BMXH）", value: this.summary.examinees.toLocaleString("zh-CN") + " 人" },
                    { label: "考点数", value: this.summary.venueCount + " 个" },
                    { label: "读取＋统计耗时", value: (this.upload.readMs / 1000).toFixed(1) + " 秒" }
                ];
            },
            allDiagnostics: function () {
                const list = [];
                if (this.result && this.result.ok) {
                    (this.result.diagnostics || []).forEach(function (d) { list.push(d); });
                } else {
                    (this.mapWarnings || []).forEach(function (d) { list.push(d); });
                    if (this.upload.status === "error" && this.upload.errorMessage) {
                        list.push({ level: "error", code: "UPLOAD_ERROR", title: this.upload.errorMessage, count: 1, samples: [] });
                    }
                }
                return list;
            },
            errorDiagnostics: function () {
                return this.allDiagnostics.filter(function (d) { return d.level === "error"; });
            },
            warningDiagnostics: function () {
                return this.allDiagnostics.filter(function (d) { return d.level === "warning"; });
            },
            infoDiagnostics: function () {
                return this.allDiagnostics.filter(function (d) { return d.level === "info"; });
            },
            distributions: function () {
                return this.result && this.result.ok ? (this.result.distributions || []) : [];
            },
            validationChecks: function () {
                if (!this.result || !this.result.ok) return [];
                const codes = new Set((this.result.diagnostics || []).map(function (d) { return d.code; }));
                const s = this.result.summary;
                return [
                    {
                        ok: !codes.has("KSZL_UNKNOWN") && !codes.has("KD_FORMAT") && !codes.has("KSZL_WITHOUT_KD"),
                        text: "必要列齐全（" + CFG.REQUIRED_COLUMNS.length + " 列），各科 KD_xx / KSZL_xx 取值规范"
                    },
                    {
                        ok: !codes.has("BMXH_EMPTY") && !codes.has("BMXH_DUPLICATE"),
                        text: "BMXH 无空值、无重复（" + s.examinees.toLocaleString("zh-CN") + " 名考生）"
                    },
                    {
                        ok: !codes.has("ROOMS_MISMATCH") && !codes.has("FOREIGN_ROOMS_MISMATCH"),
                        text: "试场数符合规则：普通科目 ceil(人数/" + CFG.ROOM_SIZE + ")，外语按语种分别 ceil 求和"
                    },
                    {
                        ok: !codes.has("SUBTOTAL_MISMATCH"),
                        text: "三张表小计校验通过：市本级逐考点 / 县区合计 / 全市合计"
                    }
                ];
            },
            mappingStatusText: function () {
                if (!this.mappingInfo.storageOk) {
                    return "无法读取 localStorage：" + (this.mappingInfo.storageError || "未知原因");
                }
                if (!this.mappingInfo.venueCount) {
                    return "localStorage 中未读取到考点代码映射";
                }
                return "localStorage 映射已读取：考点代码 " + this.mappingInfo.venueCount + " 条 · 县区 " + this.mappingInfo.countyCount + " 条";
            },
            sourceChips: function () {
                if (!this.venues.length) return [];
                const c = this.mappingCounts || {};
                return [
                    { key: "kd", label: "考点代码精确", count: c.kd || 0 },
                    { key: "kd-normalized", label: "忽略前导0", count: c.kdNormalized || 0 },
                    { key: "template", label: "模板兜底", count: c.template || 0 },
                    { key: "missing", label: "未配置", count: c.missing || 0 }
                ];
            }
        },

        methods: {
            /* ---------------- 基础工具 ---------------- */
            formatSize: formatSize,
            levelLabel: function (level) {
                return LEVEL_LABELS[level] || level;
            },
            sourceTitle: function (source) {
                return SOURCE_TITLES[source] || "";
            },
            displayCount: function (c) {
                if (!c || c.count === null || c.count === undefined) return "—";
                if (c.count === 0 && !c.rooms) return "—";
                return c.count;
            },
            displayRooms: function (c) {
                if (!c || c.count === null || c.count === undefined) return "—";
                if (c.count === 0 && !c.rooms) return "—";
                return c.rooms;
            },
            rowClass: function (row) {
                if (!row) return "";
                if (row.type === "allTotal") return "row-total row-grand";
                if (row.type === "cityTotal" || row.type === "countyTotal") return "row-total";
                return "";
            },
            blockTotalsText: function (block) {
                return (block.totalCells || []).map(function (c, i) {
                    const s = block.subjects[i];
                    const count = (c && c.count) || 0;
                    const rooms = (c && c.rooms) || 0;
                    return s.headerName + " " + count + "人/" + rooms + "场";
                }).join(" · ");
            },
            showToast: function (message, type) {
                const self = this;
                this.toast = { message: message, type: type || "info" };
                if (toastTimer) clearTimeout(toastTimer);
                toastTimer = setTimeout(function () { self.toast = null; }, 3600);
            },

            /* ---------------- 文件读取 ---------------- */
            pickFile: function () {
                if (this.busy) return;
                if (this.$refs.fileInput) this.$refs.fileInput.click();
            },
            onFileInputChange: function (event) {
                const input = event.target;
                const file = input.files && input.files[0];
                input.value = "";
                if (file) this.handleFile(file);
            },
            onDragEnter: function (event) {
                if (this.busy) return;
                const types = event.dataTransfer && event.dataTransfer.types;
                if (types && Array.prototype.indexOf.call(types, "Files") === -1) return;
                dragDepth++;
                this.dragActive = true;
            },
            onDragOver: function (event) {
                if (event.dataTransfer) event.dataTransfer.dropEffect = this.busy ? "none" : "copy";
            },
            onDragLeave: function () {
                dragDepth = Math.max(0, dragDepth - 1);
                if (!dragDepth) this.dragActive = false;
            },
            onDrop: function (event) {
                dragDepth = 0;
                this.dragActive = false;
                if (this.busy) return;
                const files = event.dataTransfer && event.dataTransfer.files;
                if (!files || !files.length) return;
                if (files.length > 1) this.showToast("一次只处理一个文件，已取第一个文件", "warning");
                this.handleFile(files[0]);
            },

            setUploadError: function (message, fileName, fileSize) {
                this.upload = Object.assign(createUploadState(), {
                    status: "error",
                    fileName: fileName || this.upload.fileName || "",
                    fileSize: fileSize || 0,
                    errorMessage: message
                });
                this.result = null;
                this.venues = [];
                this.mappingCounts = {};
            },

            handleFile: async function (file) {
                const token = ++requestToken;
                if (!file) return;
                const name = file.name || "";

                if (!/\.(xlsx|xls)$/i.test(name)) {
                    this.busy = false;
                    this.busyText = "";
                    this.busyProgress = "";
                    workbookCache = null;
                    this.setUploadError("仅支持 .xlsx / .xls 格式的 Excel 文件（当前文件：" + name + "）", name, file.size || 0);
                    this.statusText = "文件格式不支持";
                    this.showToast("仅支持 .xlsx / .xls 格式的 Excel 文件", "error");
                    return;
                }
                if (!file.size) {
                    workbookCache = null;
                    this.setUploadError("文件内容为空，请重新选择", name, 0);
                    this.statusText = "文件为空";
                    this.showToast("文件内容为空", "error");
                    return;
                }

                workbookCache = null;
                this.meta = CFG.buildDefaultMeta(name);
                this.result = null;
                this.venues = [];
                this.mappingCounts = {};
                this.upload = Object.assign(createUploadState(), {
                    status: "reading",
                    fileName: name,
                    fileSize: file.size
                });
                this.busy = true;
                this.busyText = "正在读取 Excel…";
                this.busyProgress = "大文件（数万名考生）通常需要 5–15 秒，请稍候";
                this.statusText = "正在读取文件：" + name;

                await nextPaint();
                await delay(30);
                const startedAt = performance.now();

                try {
                    const buffer = await file.arrayBuffer();
                    if (token !== requestToken) return;
                    const wb = await new Promise(function (resolve, reject) {
                        setTimeout(function () {
                            try { resolve(ER.readWorkbook(buffer)); }
                            catch (err) { reject(err); }
                        }, 20);
                    });
                    if (token !== requestToken) return;

                    const candidates = ER.inspectWorkbook(wb);
                    if (!candidates.length) {
                        throw new Error("未在文件中识别到考务数据表头（需包含 BMXH、KD_WL、KC_WL、KSZL_WL 等列，且表头需在前 12 行内）");
                    }
                    workbookCache = wb;
                    this.upload.candidates = candidates;
                    this.upload.sheetName = candidates[0].sheetName;
                    this.upload.headerRowIndex = candidates[0].headerRowIndex;
                    this.upload.status = "analyzing";

                    await this.runAnalysis(token, startedAt);
                } catch (err) {
                    if (token !== requestToken) return;
                    console.error(err);
                    workbookCache = null;
                    this.busy = false;
                    this.busyText = "";
                    this.busyProgress = "";
                    this.setUploadError(friendlyError(err), name, file.size);
                    this.statusText = "读取失败";
                    this.showToast(friendlyError(err), "error");
                }
            },

            onSheetChange: async function (event) {
                const sheetName = event.target.value;
                this.upload.sheetName = sheetName;
                const cand = this.upload.candidates.find(function (c) { return c.sheetName === sheetName; });
                if (!cand || !workbookCache || this.busy) return;
                const token = ++requestToken;
                await this.runAnalysis(token, null);
            },

            runAnalysis: async function (token, startedAt) {
                const cand = this.upload.candidates.find((c) => c.sheetName === this.upload.sheetName) || this.upload.candidates[0];
                if (!cand || !workbookCache) {
                    this.setUploadError("工作簿已失效，请重新选择文件", this.upload.fileName, this.upload.fileSize);
                    return;
                }
                this.upload.headerRowIndex = cand.headerRowIndex;
                this.upload.status = "analyzing";
                this.upload.errorMessage = "";
                this.busy = true;
                this.busyText = "正在统计与校验…";
                this.busyProgress = "工作表：" + this.upload.sheetName + " · 表头第 " + (cand.headerRowIndex + 1) + " 行";
                this.statusText = "正在统计三张安排表…";

                await nextPaint();
                const start = typeof startedAt === "number" ? startedAt : performance.now();

                let result;
                let maps;
                try {
                    maps = VM.loadMappings();
                    this.applyMappingInfo(maps);
                    const parsed = ER.parseSheet(workbookCache, this.upload.sheetName, cand.headerRowIndex);
                    result = Stats.analyze(parsed, maps);
                } catch (err) {
                    if (token !== requestToken) return;
                    console.error(err);
                    this.finishWithError(friendlyError(err));
                    return;
                }
                if (token !== requestToken) return;

                if (!result || !result.ok) {
                    this.finishWithError((result && result.error) || "统计失败");
                    return;
                }

                this.result = result;
                this.venues = result.venueReport.venues || [];
                this.mappingCounts = result.venueReport.counts || {};
                this.upload.status = "ready";
                this.upload.readMs = Math.round(performance.now() - start);
                this.busy = false;
                this.busyText = "";
                this.busyProgress = "";
                const now = new Date().toLocaleTimeString("zh-CN", { hour12: false });
                this.statusText = "已生成 3 张表 · " + result.summary.venueCount + " 个考点 · " +
                    result.summary.examinees.toLocaleString("zh-CN") + " 名考生 · " + now;
                this.showToast("统计完成，可查看下方三张表并导出 Excel", "success");
            },

            finishWithError: function (message) {
                this.busy = false;
                this.busyText = "";
                this.busyProgress = "";
                this.result = null;
                this.venues = [];
                this.mappingCounts = {};
                this.upload.status = "error";
                this.upload.errorMessage = message;
                this.statusText = "统计失败";
                this.showToast(message, "error");
            },

            /* ---------------- 映射 ---------------- */
            applyMappingInfo: function (maps) {
                this.mappingInfo = {
                    storageOk: maps.storageOk,
                    storageError: maps.storageError,
                    venueCount: maps.venueRows.length,
                    countyCount: maps.countyRows.length,
                    loadedAt: new Date().toLocaleTimeString("zh-CN", { hour12: false })
                };
                this.mapWarnings = maps.warnings || [];
            },
            refreshMapping: async function () {
                if (this.busy) return;
                if (this.isReady && workbookCache && this.upload.candidates.length) {
                    const token = ++requestToken;
                    await this.runAnalysis(token, null);
                } else if (this.upload.status !== "reading") {
                    const maps = VM.loadMappings();
                    this.applyMappingInfo(maps);
                    this.showToast("已重新读取映射；上传考务数据后生效", "info");
                }
            },

            /* ---------------- 元信息 / 导出 / 清空 ---------------- */
            resetMeta: function () {
                this.meta = CFG.buildDefaultMeta(this.upload.fileName || "");
                this.showToast("已按文件名恢复默认标题与日期", "info");
            },
            exportExcel: async function () {
                if (!this.isReady || this.busy) return;
                this.busy = true;
                this.busyText = "正在生成 Excel…";
                this.busyProgress = "共 3 个 Sheet，样式对齐 2026 模板";
                await nextPaint();
                try {
                    const safeTitle = String(this.meta.title || "考点安排表").replace(/[\\/:*?"<>|]/g, "_");
                    const fileName = safeTitle + ".xlsx";
                    await Exporter.download(this.displayBlocks, fileName);
                    this.statusText = "已导出 Excel：" + fileName;
                    this.showToast("已开始下载：" + fileName, "success");
                } catch (err) {
                    console.error(err);
                    this.showToast("导出失败：" + friendlyError(err), "error");
                } finally {
                    this.busy = false;
                    this.busyText = "";
                    this.busyProgress = "";
                }
            },
            clearAll: function () {
                if (this.busy) return;
                requestToken++;
                workbookCache = null;
                dragDepth = 0;
                this.dragActive = false;
                this.upload = createUploadState();
                this.result = null;
                this.venues = [];
                this.mappingCounts = {};
                this.meta = CFG.buildDefaultMeta("");
                this.statusText = "等待上传考务数据 Excel";
                this.toast = null;
            }
        },

        mounted: function () {
            this.applyMappingInfo(VM.loadMappings());
        }
    });

    app.mount("#app");
})();
