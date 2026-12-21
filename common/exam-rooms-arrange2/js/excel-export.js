(function (root, factory) {
    const api = factory(root);
    if (typeof module === 'object' && module.exports) module.exports = api;
    root.Era2 = Object.assign(root.Era2 || {}, api);
})(typeof globalThis !== 'undefined' ? globalThis : this, function (root) {
    'use strict';

    function getJSZip() {
        if (root.JSZip) return root.JSZip;
        if (typeof require === 'function') {
            try {
                return require('../../../lib/jszip/3.10.1/jszip.min.js');
            } catch (e) {
                return null;
            }
        }
        return null;
    }

    function getModels() {
        if (root.Era2 && root.Era2.colIndexToLetter) return root.Era2;
        if (typeof require === 'function') {
            try {
                return require('./models.js');
            } catch (e) {
                return root.Era2 || {};
            }
        }
        return root.Era2 || {};
    }

    function xmlEscape(s) {
        return String(s === null || s === undefined ? '' : s)
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;');
    }

    function xmlUnescape(s) {
        return String(s || '')
            .replace(/&lt;/g, '<')
            .replace(/&gt;/g, '>')
            .replace(/&quot;/g, '"')
            .replace(/&apos;/g, "'")
            .replace(/&amp;/g, '&');
    }

    function attrOf(tag, name) {
        const re = new RegExp('(?:^|\\s)' + name + '="([^"]*)"', 'i');
        const m = tag.match(re);
        return m ? m[1] : '';
    }

    function resolveZipPath(baseDir, target) {
        let t = xmlUnescape(String(target || '')).replace(/\\/g, '/');
        if (t.startsWith('/')) {
            t = t.replace(/^\/+/, '');
            baseDir = '';
        }
        const parts = (baseDir ? baseDir.split('/') : []).concat(t.split('/'));
        const out = [];
        parts.forEach(function (p) {
            if (!p || p === '.') return;
            if (p === '..') out.pop();
            else out.push(p);
        });
        return out.join('/');
    }

    async function findFirstSheetPath(zip) {
        const wbFile = zip.file('xl/workbook.xml');
        if (!wbFile) throw new Error('模板文件缺少 xl/workbook.xml');
        const wbXml = await wbFile.async('string');
        const sheetTags = wbXml.match(/<sheet\b[^>]*>/gi) || [];
        if (!sheetTags.length) throw new Error('模板文件中没有工作表');
        const firstTag = sheetTags[0];
        let rid = attrOf(firstTag, 'r:id');
        if (!rid) rid = attrOf(firstTag, 'id');
        if (!rid) throw new Error('无法确定第一个工作表的关系 ID');

        const relsFile = zip.file('xl/_rels/workbook.xml.rels');
        if (!relsFile) throw new Error('模板文件缺少工作簿关系文件');
        const relsXml = await relsFile.async('string');
        const relTags = relsXml.match(/<Relationship\b[^>]*>/gi) || [];
        let target = '';
        for (let i = 0; i < relTags.length; i++) {
            if (attrOf(relTags[i], 'Id') === rid) {
                target = attrOf(relTags[i], 'Target');
                break;
            }
        }
        if (!target) throw new Error('无法定位第一个工作表文件');
        return resolveZipPath('xl', target);
    }

    function patchCellInInner(inner, ref, colIdx, colLetters, value) {
        const m = getModels();
        const cellRe = new RegExp('<c\\b[^>]*?\\br="' + ref + '"[^>]*?(?:\\/>|>[\\s\\S]*?<\\/c>)');
        const found = inner.match(cellRe);
        let sAttr = '';
        if (found) {
            const openTag = found[0].slice(0, found[0].indexOf('>') + 1);
            const sm = openTag.match(/\bs="(\d+)"/);
            if (sm) sAttr = ' s="' + sm[1] + '"';
            const newCell = '<c r="' + ref + '"' + sAttr + ' t="inlineStr"><is><t xml:space="preserve">' + xmlEscape(value) + '</t></is></c>';
            return inner.slice(0, found.index) + newCell + inner.slice(found.index + found[0].length);
        }

        const newCell = '<c r="' + ref + '" t="inlineStr"><is><t xml:space="preserve">' + xmlEscape(value) + '</t></is></c>';
        const anyCellRe = /<c\b[^>]*?\br="([A-Z]+)(\d+)"[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g;
        let cm;
        while ((cm = anyCellRe.exec(inner))) {
            const ci = m.colLetterToIndex ? m.colLetterToIndex(cm[1]) : -1;
            if (ci > colIdx) {
                return inner.slice(0, cm.index) + newCell + inner.slice(cm.index);
            }
        }
        return inner + newCell;
    }

    function patchRowXml(rowXml, rowNum, writes, m) {
        let openTag;
        let inner;
        if (/\/>\s*$/.test(rowXml)) {
            openTag = rowXml.replace(/\/>\s*$/, '>');
            inner = '';
        } else {
            const gt = rowXml.indexOf('>');
            openTag = rowXml.slice(0, gt + 1);
            const closeIdx = rowXml.lastIndexOf('</row>');
            inner = rowXml.slice(gt + 1, closeIdx);
        }

        const sorted = writes.slice().sort(function (a, b) {
            return a.colIdx - b.colIdx;
        });
        sorted.forEach(function (w) {
            const letters = m.colIndexToLetter(w.colIdx);
            const ref = letters + rowNum;
            inner = patchCellInInner(inner, ref, w.colIdx, letters, w.value);
        });
        return openTag + inner + '</row>';
    }

    /**
     * 根据原始工作簿回填试场号、座位号两列。
     * @param {ArrayBuffer|Uint8Array} arrayBuffer 原始 xlsx
     * @param {{roomNoCol:number, seatNoCol:number, writes:Array<{rowNumber:number,roomNo:string,seatNo:string}>}} options
     * @returns {Promise<Uint8Array>} 新 xlsx 字节
     */
    async function patchWorkbook(arrayBuffer, options) {
        const JSZipLib = getJSZip();
        if (!JSZipLib) throw new Error('未加载 JSZip 库，无法导出 Excel');
        const m = getModels();
        const opts = options || {};
        if (!Number.isInteger(opts.roomNoCol) || opts.roomNoCol < 0 || !Number.isInteger(opts.seatNoCol) || opts.seatNoCol < 0) {
            throw new Error('模板中缺少“试场号”或“座位号”列，无法回填导出');
        }
        const writes = opts.writes || [];
        if (!writes.length) throw new Error('没有可写入的编排数据');

        const zip = await JSZipLib.loadAsync(arrayBuffer);
        const sheetPath = await findFirstSheetPath(zip);
        const sheetFile = zip.file(sheetPath);
        if (!sheetFile) throw new Error('模板中找不到第一个工作表：' + sheetPath);
        const sheetXml = await sheetFile.async('string');

        const writesByRow = new Map();
        writes.forEach(function (w) {
            if (!Number.isInteger(w.rowNumber) || w.rowNumber < 1) return;
            if (!writesByRow.has(w.rowNumber)) writesByRow.set(w.rowNumber, []);
            writesByRow.get(w.rowNumber).push({
                colIdx: opts.roomNoCol,
                value: w.roomNo === null || w.roomNo === undefined ? '' : String(w.roomNo)
            });
            writesByRow.get(w.rowNumber).push({
                colIdx: opts.seatNoCol,
                value: w.seatNo === null || w.seatNo === undefined ? '' : String(w.seatNo)
            });
        });

        const rowRe = /<row\b[^>]*?\br="(\d+)"[^>]*?(?:\/>|>[\s\S]*?<\/row>)/g;
        let out = '';
        let last = 0;
        let match;
        const found = new Set();
        while ((match = rowRe.exec(sheetXml))) {
            const rowNum = Number(match[1]);
            if (!writesByRow.has(rowNum)) continue;
            out += sheetXml.slice(last, match.index);
            out += patchRowXml(match[0], rowNum, writesByRow.get(rowNum), m);
            last = match.index + match[0].length;
            found.add(rowNum);
        }
        out += sheetXml.slice(last);

        const missing = Array.from(writesByRow.keys()).filter(function (r) {
            return !found.has(r);
        }).sort(function (a, b) {
            return a - b;
        });
        if (missing.length) {
            const pieces = missing.map(function (rowNum) {
                const writesForRow = writesByRow.get(rowNum);
                const cells = writesForRow.slice().sort(function (a, b) {
                    return a.colIdx - b.colIdx;
                }).map(function (w) {
                    const ref = m.colIndexToLetter(w.colIdx) + rowNum;
                    return '<c r="' + ref + '" t="inlineStr"><is><t xml:space="preserve">' + xmlEscape(w.value) + '</t></is></c>';
                }).join('');
                return '<row r="' + rowNum + '">' + cells + '</row>';
            }).join('');
            const idx = out.indexOf('</sheetData>');
            if (idx < 0) throw new Error('模板工作表结构异常，未找到 sheetData 结束标记');
            out = out.slice(0, idx) + pieces + out.slice(idx);
        }

        zip.file(sheetPath, out);
        return await zip.generateAsync({type: 'uint8array', compression: 'DEFLATE'});
    }

    return {
        patchWorkbook: patchWorkbook
    };
});
