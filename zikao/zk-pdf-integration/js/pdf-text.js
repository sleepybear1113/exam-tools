/**
 * PDF 文字层提取（基于 pdf.js，全局 pdfjsLib 由 index.html 中的普通脚本提供）
 *
 * 职责：
 *   1. 逐页调用 getTextContent() 取出文本项
 *   2. 按坐标把文本项还原成“行”（近似 PDFBox PDFTextStripper 的阅读顺序）
 *   3. 统计有效字符数，用于判断 PDF 是否为文本型 PDF
 */
import * as pdfjsLib from '../../../lib/pdfjs/5.4.394/pdf.min.js';

// pdf.js 5.x 为 ES Module，worker 同样以 module 方式加载；在此统一配置，避免依赖全局变量
pdfjsLib.GlobalWorkerOptions.workerSrc =
    new URL('../../../lib/pdfjs/5.4.394/pdf.worker.min.js', import.meta.url).href;

/**
 * 把 pdf.js 的文本项还原为行数组
 * @param {Array} items getTextContent().items
 * @returns {{ lines: string[], charCount: number, signatureAnchor: null | { x: number, y: number, width: number, height: number } }}
 */
export function linesFromItems(items) {
    const glyphs = [];
    let charCount = 0;
    let signatureAnchor = null;

    for (const item of items || []) {
        if (!item || typeof item.str !== 'string') continue;
        const str = item.str;
        charCount += str.replace(/\s/g, '').length;

        const t = item.transform || [10, 0, 0, 10, 0, 0];
        const x = Number(t[4]) || 0;
        const y = Number(t[5]) || 0;
        // 字号：取文本矩阵的纵向缩放，退化时取横向缩放
        const fs = Math.hypot(Number(t[2]) || 0, Number(t[3]) || 0)
            || Math.hypot(Number(t[0]) || 0, Number(t[1]) || 0)
            || 10;

        // 记录本页最靠左的“审核人签名”文字项，用于自动定位签名图片
        // 注意：getTextContent 返回的 transform 为 PDF 用户坐标（原点在左下角，y 向上）
        if (str.replace(/\s/g, '').includes('审核人签名')) {
            const w = Number(item.width) > 0
                ? Number(item.width)
                : fs * str.replace(/\s/g, '').length;
            const candidate = { x, y, width: w, height: Number(item.height) || fs, fontSize: fs };
            if (!signatureAnchor
                || candidate.x < signatureAnchor.x - 0.5
                || (Math.abs(candidate.x - signatureAnchor.x) <= 0.5 && candidate.y < signatureAnchor.y)) {
                signatureAnchor = candidate;
            }
        }

        // 空白文本项不参与分行
        const compact = str.replace(/[ \t]/g, '');
        if (!compact) continue;

        glyphs.push({ str: compact, x, y, fs });
    }

    if (!glyphs.length) {
        return { lines: [], charCount, signatureAnchor };
    }

    // 从上到下、从左到右排序
    glyphs.sort((a, b) => (b.y - a.y) || (a.x - b.x));

    const clusters = [];
    for (const g of glyphs) {
        const cur = clusters[clusters.length - 1];
        const tol = cur ? Math.max(cur.fs, g.fs) * 0.5 : 0;
        if (cur && Math.abs(cur.y - g.y) <= tol) {
            cur.items.push(g);
            if (g.fs > cur.fs) cur.fs = g.fs;
        } else {
            clusters.push({ y: g.y, fs: g.fs, items: [g] });
        }
    }

    const lines = [];
    for (const cluster of clusters) {
        cluster.items.sort((a, b) => a.x - b.x);
        const line = cluster.items
            .map((g) => g.str)
            .join('')
            .replace(/ /g, '')
            .trim();
        if (line) lines.push(line);
    }

    return { lines, charCount, signatureAnchor };
}

/**
 * 提取 PDF 每页的文字行
 * @param {Uint8Array} bytes 原始 PDF 字节
 * @param {{ onProgress?: (page: number, total: number) => void }} [options]
 * @returns {Promise<{ pageCount: number, pages: Array<{ lines: string[], charCount: number }>, totalChars: number, pagesWithText: number }>}
 */
export async function extractPdfText(bytes, options = {}) {
    // pdf.js 会把传入的 data 转移（detach）给 worker，复制一份保留原始字节给 pdf-lib 使用
    const data = new Uint8Array(bytes);

    const loadingTask = pdfjsLib.getDocument({
        data,
        isEvalSupported: false,
        disableFontFace: true,
        // 若后续遇到个别 PDF 中文乱码，可放置 cmaps 目录并在此配置：
        // cMapUrl: './lib/pdfjs/5.4.394/cmaps/',
        // cMapPacked: true,
    });

    let doc;
    try {
        doc = await loadingTask.promise;
    } catch (err) {
        // PDF 已加密时 pdf.js 的 loadingTask 可能单独保存了 onPassword 状态，做一次兜底提示
        if (loadingTask && typeof loadingTask.destroy === 'function') {
            loadingTask.destroy().catch(() => {});
        }
        throw err;
    }

    const pages = [];
    let totalChars = 0;
    let pagesWithText = 0;

    try {
        const pageCount = doc.numPages;
        for (let p = 1; p <= pageCount; p++) {
            const page = await doc.getPage(p);
            const content = await page.getTextContent();
            const { lines, charCount, signatureAnchor } = linesFromItems(content.items);
            const viewport = page.getViewport({ scale: 1 });
            pages.push({
                lines,
                charCount,
                pageWidth: viewport.width,
                pageHeight: viewport.height,
                pageRotate: page.rotate || 0,
                signatureAnchor,
            });
            totalChars += charCount;
            if (charCount > 0) pagesWithText++;
            page.cleanup();
            if (typeof options.onProgress === 'function') {
                options.onProgress(p, pageCount);
            }
        }
        return { pageCount: doc.numPages, pages, totalChars, pagesWithText };
    } finally {
        // 释放 pdf.js 文档资源（worker、字体缓存等）
        try {
            await doc.destroy();
        } catch {
            /* ignore */
        }
    }
}
