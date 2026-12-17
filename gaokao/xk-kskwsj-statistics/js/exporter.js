/**
 * 导出 Excel：把三张安排表写成 3 个 Sheet，版式对齐 2026 模板
 * （宋体、细边框、标题/日期/时段/科目多级表头合并、人数/试场数两列、宽高与打印设置）。
 *
 * 依赖仓库内 lib/exceljs/4.4.0/exceljs.min.js（浏览器全局 ExcelJS）。
 * SheetJS CE 不支持写样式，因此导出使用 ExcelJS，读取仍使用 SheetJS。
 */
(function (root, factory) {
    const api = factory(root);
    if (typeof module === "object" && module.exports) module.exports = api;
    root.XkExporter = api;
})(typeof window !== "undefined" ? window : globalThis, function (root) {
    "use strict";

    const CFG = root.XkConfig;
    const FONT_NAME = "宋体";

    function thinBorder() {
        return {
            top: { style: "thin" },
            left: { style: "thin" },
            bottom: { style: "thin" },
            right: { style: "thin" }
        };
    }

    function styleCell(cell, opts) {
        opts = opts || {};
        cell.font = { name: FONT_NAME, size: opts.size || 14, bold: !!opts.bold };
        const alignment = {
            vertical: "middle",
            wrapText: opts.wrapText !== undefined ? opts.wrapText : true
        };
        if (opts.horizontal) alignment.horizontal = opts.horizontal;
        cell.alignment = alignment;
        if (opts.border) cell.border = thinBorder();
    }

    function mergeStyled(ws, range, value, opts) {
        const parts = range.split(":");
        const start = parts[0];
        const end = parts[1] || parts[0];
        const tl = ws.getCell(start);
        const br = ws.getCell(end);
        if (start !== end) ws.mergeCells(range);
        for (let r = tl.row; r <= br.row; r++) {
            for (let c = tl.col; c <= br.col; c++) {
                styleCell(ws.getCell(r, c), opts);
            }
        }
        tl.value = value;
        return tl;
    }

    function displayCount(c) {
        if (!c || c.count === null || c.count === undefined) return "—";
        if (c.count === 0 && !c.rooms) return "—";
        return c.count;
    }

    function displayRooms(c) {
        if (!c || c.count === null || c.count === undefined) return "—";
        if (c.count === 0 && !c.rooms) return "—";
        return c.rooms;
    }

    function wrapName(name) {
        const s = String(name === null || name === undefined ? "" : name);
        return CFG.EXPORT_NAME_WRAPS[s] || s;
    }

    function columnWidths(layout) {
        if (layout === "four") {
            return [25.375, 12.625, 12.625, 13.625, 13.625, 13.625, 13.625, 12.625, 12.625];
        }
        return [25.375, 12.625, 12.625, 13.625, 13.625, 13.625, 13.625];
    }

    function subjectText(s) {
        return s.headerText || ((s.headerName || s.name) + "(" + s.time + ")");
    }

    function buildSheet(wb, sheet) {
        const ExcelJS = root.ExcelJS;
        const ws = wb.addWorksheet(sheet.sheetName, {
            views: [{ state: "normal" }],
            pageSetup: {
                paperSize: 9,
                orientation: "landscape",
                fitToPage: true,
                fitToWidth: 1,
                fitToHeight: 0,
                margins: { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 }
            }
        });

        const subjects = sheet.subjects || [];
        const periods = sheet.periods || [];
        const rows = sheet.rows || [];
        const colCount = 1 + subjects.length * 2;

        ws.columns = columnWidths(sheet.layout).slice(0, colCount).map(function (w) { return { width: w }; });

        const lastCol = ws.getColumn(colCount).letter;
        const colLetter = function (n) { return ws.getColumn(n).letter; };

        /* 第 1 行：标题 */
        ws.getRow(1).height = 22.5;
        mergeStyled(ws, "A1:" + lastCol + "1", sheet.title || "", {
            size: 18,
            horizontal: "center",
            border: false,
            wrapText: true
        });

        /* 第 2-5 行：多级表头 */
        [2, 3, 4, 5].forEach(function (r) { ws.getRow(r).height = 18.75; });
        mergeStyled(ws, "A2:A5", "考点名称", { border: true, horizontal: "center", wrapText: true });

        if (subjects.length) {
            mergeStyled(ws, "B2:" + lastCol + "2", sheet.dateLabel || "", { border: true, horizontal: "center", wrapText: true });
        }

        // 第 3 行：上午 / 下午（按 periods 自动合并）
        let subjectOffset = 0;
        periods.forEach(function (period) {
            const startCol = 2 + subjectOffset * 2;
            const endCol = startCol + period.span * 2 - 1;
            mergeStyled(ws, colLetter(startCol) + "3:" + colLetter(endCol) + "3", period.label, {
                border: true, horizontal: "center", wrapText: true
            });
            subjectOffset += period.span;
        });

        // 第 4 行：科目(时间)，每个科目占 2 列
        subjects.forEach(function (s, i) {
            const c1 = 2 + i * 2;
            mergeStyled(ws, colLetter(c1) + "4:" + colLetter(c1 + 1) + "4", subjectText(s), {
                border: true, horizontal: "center", wrapText: true
            });
        });

        // 第 5 行：人数 / 试场数
        subjects.forEach(function (s, i) {
            const c1 = 2 + i * 2;
            ws.getCell(5, c1).value = "人数";
            ws.getCell(5, c1 + 1).value = "试场数";
            styleCell(ws.getCell(5, c1), { border: true, horizontal: "center", wrapText: true });
            styleCell(ws.getCell(5, c1 + 1), { border: true, horizontal: "center", wrapText: true });
        });

        /* 第 6 行起：数据行 + 合计行 */
        let r = 6;
        rows.forEach(function (row) {
            const cellName = wrapName(row.name);
            ws.getRow(r).height = (String(cellName).indexOf("\n") >= 0 || String(row.name || "").length > 11) ? 37.5 : 18.75;

            const nameCell = ws.getCell(r, 1);
            nameCell.value = cellName;
            styleCell(nameCell, { border: true, wrapText: true });

            subjects.forEach(function (s, i) {
                const c = row.cells ? row.cells[i] : null;

                const countCell = ws.getCell(r, 2 + i * 2);
                countCell.value = displayCount(c);
                styleCell(countCell, { border: true, horizontal: "center", wrapText: true });
                if (typeof countCell.value === "number") countCell.numFmt = "0";

                const roomCell = ws.getCell(r, 3 + i * 2);
                roomCell.value = displayRooms(c);
                styleCell(roomCell, { border: true, horizontal: "center", wrapText: true });
                if (typeof roomCell.value === "number") roomCell.numFmt = "0";
            });
            r++;
        });

        return ws;
    }

    function buildWorkbook(sheets) {
        const ExcelJS = root.ExcelJS;
        if (!ExcelJS) throw new Error("ExcelJS 未加载，无法导出 Excel");
        const wb = new ExcelJS.Workbook();
        wb.creator = "选考学考考点安排表工具";
        wb.created = new Date();
        wb.modified = new Date();
        (sheets || []).forEach(function (sheet) { buildSheet(wb, sheet); });
        return wb;
    }

    async function exportBuffer(sheets) {
        const wb = buildWorkbook(sheets);
        return wb.xlsx.writeBuffer();
    }

    async function download(sheets, fileName) {
        const buf = await exportBuffer(sheets);
        const blob = new Blob([buf], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url;
        a.download = fileName || "考点安排表.xlsx";
        a.style.display = "none";
        document.body.appendChild(a);
        a.click();
        a.remove();
        setTimeout(function () { URL.revokeObjectURL(url); }, 4000);
    }

    return {
        buildWorkbook: buildWorkbook,
        exportBuffer: exportBuffer,
        download: download
    };
});
