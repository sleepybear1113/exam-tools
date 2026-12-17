/**
 * Excel 读取：用 SheetJS 读取工作簿、识别考务数据表头、提取行数据。
 * 大文件（约 4.6 万行 × 48 列）使用 dense 模式读取，减少内存与耗时。
 * 只在浏览器内存中处理，不发起任何网络请求。
 */
(function (root, factory) {
    const api = factory(root);
    if (typeof module === "object" && module.exports) module.exports = api;
    root.XkExcel = api;
})(typeof window !== "undefined" ? window : globalThis, function (root) {
    "use strict";

    const CFG = root.XkConfig;

    function cellText(v) {
        if (v === null || v === undefined) return "";
        return String(v).replace(/\u00a0/g, " ").trim();
    }

    function makeError(message, code, cause) {
        const err = new Error(message);
        err.code = code || "";
        if (cause) err.cause = cause;
        return err;
    }

    /**
     * 读取工作簿。buffer 为 ArrayBuffer / Uint8Array / Buffer。
     * dense:true 时工作表数据保存在 ws["!data"]，sheet_to_json 仍可直接使用。
     */
    function readWorkbook(buffer) {
        const XLSX = root.XLSX;
        if (!XLSX) throw makeError("SheetJS 未加载，无法读取 Excel", "NO_XLSX");
        const bytes = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
        try {
            return XLSX.read(bytes, {
                type: "array",
                dense: true,
                cellDates: false,
                cellStyles: false,
                cellNF: false,
                cellHTML: false,
                cellText: false
            });
        } catch (cause) {
            throw makeError("无法解析该文件，请确认它是未损坏、未加密的 .xlsx / .xls 文件", "READ_FAILED", cause);
        }
    }

    /** 只读取工作表前 maxRows 行，用于探测表头（避免整表转换） */
    function peekRows(wb, sheetName, maxRows) {
        const XLSX = root.XLSX;
        const ws = wb.Sheets[sheetName];
        if (!ws) return [];
        const rows = XLSX.utils.sheet_to_json(ws, {
            header: 1,
            raw: true,
            defval: "",
            blankrows: true,
            range: { s: { r: 0, c: 0 }, e: { r: Math.max(0, (maxRows || 12) - 1), c: 96 } }
        });
        return rows.map(function (row) {
            const out = (row || []).map(cellText);
            while (out.length && out[out.length - 1] === "") out.pop();
            return out;
        });
    }

    /** 在一段行中寻找考务数据表头行（必须含 BMXH，且覆盖至少 80% 必要列） */
    function detectHeaderRow(rows) {
        let best = null;
        rows.forEach(function (row, index) {
            const set = new Set(row);
            if (!set.has("BMXH")) return;
            const missing = CFG.REQUIRED_COLUMNS.filter(function (c) { return !set.has(c); });
            const matched = CFG.REQUIRED_COLUMNS.length - missing.length;
            if (matched / CFG.REQUIRED_COLUMNS.length < 0.8) return;
            if (!best || matched > best.matched) {
                best = { headerRowIndex: index, matched: matched, missingColumns: missing };
            }
        });
        return best;
    }

    /** 检查工作簿里有哪些工作表可用作考务数据源 */
    function inspectWorkbook(wb) {
        const candidates = [];
        (wb.SheetNames || []).forEach(function (name) {
            let rows;
            try {
                rows = peekRows(wb, name, 12);
            } catch (e) {
                return;
            }
            const hit = detectHeaderRow(rows);
            if (hit) {
                candidates.push({
                    sheetName: name,
                    headerRowIndex: hit.headerRowIndex,
                    matchedColumns: hit.matched,
                    missingColumns: hit.missingColumns
                });
            }
        });
        return candidates;
    }

    /** 从指定工作表的 headerRowIndex 行开始读取表头与数据行 */
    function parseSheet(wb, sheetName, headerRowIndex) {
        const XLSX = root.XLSX;
        const ws = wb.Sheets[sheetName];
        if (!ws) throw makeError("未找到工作表：" + sheetName, "SHEET_NOT_FOUND");
        const startRow = Math.max(0, Number(headerRowIndex) || 0);
        let rows;
        try {
            rows = XLSX.utils.sheet_to_json(ws, {
                header: 1,
                raw: true,
                defval: "",
                blankrows: false,
                range: startRow
            });
        } catch (cause) {
            throw makeError("读取工作表「" + sheetName + "」失败：" + (cause && cause.message ? cause.message : cause), "PARSE_FAILED", cause);
        }
        if (!rows.length) return { header: [], dataRows: [], headerRowIndex: startRow };
        const header = (rows[0] || []).map(cellText);
        while (header.length && header[header.length - 1] === "") header.pop();
        const dataRows = rows.slice(1).filter(function (r) {
            return r && r.some(function (v) { return cellText(v) !== ""; });
        });
        return { header: header, dataRows: dataRows, headerRowIndex: startRow };
    }

    return {
        cellText: cellText,
        readWorkbook: readWorkbook,
        peekRows: peekRows,
        inspectWorkbook: inspectWorkbook,
        parseSheet: parseSheet
    };
});
