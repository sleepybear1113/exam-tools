/**
 * PDF 拼装导出（基于 pdf-lib，全局 PDFLib 由 index.html 中的普通脚本提供）
 *
 * 对应 Java 版 IntegrationPdfLogic 中“创建输出 PDF、可选叠加签名图片、保存”的部分。
 */

/**
 * 签名图片的排版参数
 *
 * 原 Java 版使用固定坐标 (428, 3430) 与图片原始像素尺寸，只对特定扫描页尺寸成立；
 * 这里改为以每页“审核人签名:”文字为锚点自动定位：
 *   - 水平方向：紧贴该文字右侧 gap 点
 *   - 垂直方向：与标签文字视觉居中，图片高度 = 标签字号 × heightFactor
 * 找不到锚点（如该页没有“审核人签名”或页数异常）时，退回页面左下角的按比例位置。
 */
export const SIGNATURE_STYLE = Object.freeze({
    gap: 6,
    heightFactor: 2.6,
    maxWidthRatio: 0.24,
    topAlign: 0.95,      // 图片顶边相对文字基线的高度（以字号计），约等于 CJK 字顶
    fallbackX: 0.11,     // 兜底：页面宽度比例
    fallbackY: 0.06,     // 兜底：页面高度比例（图片顶边）
});

function isPng(bytes) {
    const sig = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a];
    return bytes.length >= 8 && sig.every((b, i) => bytes[i] === b);
}

function isJpeg(bytes) {
    return bytes.length >= 3 && bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff;
}

/**
 * 把任意浏览器可解码的图片（GIF/BMP/WebP 等）转成 pdf-lib 能嵌入的 PNG / JPG 字节
 * @param {File} file
 * @returns {Promise<{ kind: 'png' | 'jpg', bytes: Uint8Array }>}
 */
export async function normalizeSignatureImage(file) {
    const bytes = new Uint8Array(await file.arrayBuffer());
    if (isPng(bytes)) return { kind: 'png', bytes };
    if (isJpeg(bytes)) return { kind: 'jpg', bytes };

    let bitmap;
    try {
        bitmap = await createImageBitmap(file);
    } catch {
        throw new Error('签名图片无法解析，请更换为 PNG / JPG 图片。');
    }

    try {
        const canvas = document.createElement('canvas');
        canvas.width = bitmap.width;
        canvas.height = bitmap.height;
        const ctx = canvas.getContext('2d');
        if (!ctx) throw new Error('浏览器无法创建画布');
        ctx.drawImage(bitmap, 0, 0);
        const blob = await new Promise((resolve, reject) => {
            canvas.toBlob((b) => (b ? resolve(b) : reject(new Error('签名图片转换失败'))), 'image/png');
        });
        return { kind: 'png', bytes: new Uint8Array(await blob.arrayBuffer()) };
    } finally {
        if (typeof bitmap.close === 'function') bitmap.close();
    }
}

/**
 * 计算签名图片在页面上的绘制矩形（单位：pt，PDF 坐标原点在左下角）
 * @param {{ x: number, y: number, width: number, height: number, fontSize: number } | null | undefined} anchor
 * @param {number} pageWidth
 * @param {number} pageHeight
 * @param {number} imgWidth
 * @param {number} imgHeight
 * @returns {{ x: number, y: number, width: number, height: number }}
 */
function computeSignatureBox(anchor, pageWidth, pageHeight, imgWidth, imgHeight) {
    const safeW = Math.max(1, imgWidth);
    const safeH = Math.max(1, imgHeight);
    const aspect = safeW / safeH;

    const fs = anchor && anchor.fontSize > 0 ? anchor.fontSize : 10.8;
    let height = fs * SIGNATURE_STYLE.heightFactor;
    let width = height * aspect;
    const maxWidth = pageWidth * SIGNATURE_STYLE.maxWidthRatio;
    if (width > maxWidth) {
        width = maxWidth;
        height = width / aspect;
    }

    let x;
    let yTop;
    if (anchor) {
        x = anchor.x + anchor.width + SIGNATURE_STYLE.gap;
        // 以“审核人签名:”行顶部对齐：签名图片向下延展，避免白底盖住上一行文字（如“盖章”行）
        yTop = anchor.y + fs * SIGNATURE_STYLE.topAlign;
        if (x + width > pageWidth - 4) {
            // 右侧空间不足时按剩余宽度等比缩小，至少保留极小可见尺寸
            width = Math.max(fs, pageWidth - 4 - x);
            height = width / aspect;
        }
    } else {
        x = pageWidth * SIGNATURE_STYLE.fallbackX;
        yTop = pageHeight * SIGNATURE_STYLE.fallbackY;
    }

    return {
        x,
        y: yTop - height,
        width,
        height,
    };
}

/**
 * 生成重排整合后的 PDF
 * @param {Uint8Array} pdfBytes 原始 PDF 字节
 * @param {number[]} pageIndexes 按输出顺序排列的 0 基页索引（可重复）
 * @param {File | null} [signatureFile] 签名图片（可选）
 * @param {{ onProgress?: (stage: string, percent?: number) => void, pageAnchors?: Array<{ signatureAnchor?: object | null }> }} [options]
 *        pageAnchors：与原始 PDF 页索引对应的锚点信息（来自文字层提取），用于定位签名图片
 * @returns {Promise<Uint8Array>}
 */
export async function buildIntegratedPdf(pdfBytes, pageIndexes, signatureFile = null, options = {}) {
    const PDFDocument = globalThis.PDFLib && globalThis.PDFLib.PDFDocument;
    if (!PDFDocument) {
        throw new Error('pdf-lib 尚未加载，请检查 lib/pdf-lib 目录与 index.html 引用。');
    }

    if (!Array.isArray(pageIndexes) || pageIndexes.length === 0) {
        throw new Error('没有可输出的页面。');
    }

    const report = (stage, percent) => {
        if (typeof options.onProgress === 'function') options.onProgress(stage, percent);
    };

    report('正在读取原始 PDF…', 60);
    const srcDoc = await PDFDocument.load(pdfBytes);

    const outDoc = await PDFDocument.create();

    // 签名图片只嵌入一次，所有页面复用同一个 XObject
    let image = null;
    if (signatureFile) {
        report('正在处理签名图片…', 64);
        const normalized = await normalizeSignatureImage(signatureFile);
        image = normalized.kind === 'png'
            ? await outDoc.embedPng(normalized.bytes)
            : await outDoc.embedJpg(normalized.bytes);
    }

    report('正在拷贝并重排页面…', 72);
    // 传入含重复索引的数组：pdf-lib 会按顺序为每个索引生成一份页面拷贝
    const copiedPages = await outDoc.copyPages(srcDoc, pageIndexes);

    if (image) {
        report('正在叠加签名图片…', 84);
        const anchors = Array.isArray(options.pageAnchors) ? options.pageAnchors : [];
        copiedPages.forEach((page, i) => {
            const originalIndex = pageIndexes[i];
            const anchor = anchors[originalIndex] && anchors[originalIndex].signatureAnchor;
            const box = computeSignatureBox(
                anchor,
                page.getWidth(),
                page.getHeight(),
                image.width,
                image.height
            );
            page.drawImage(image, {
                x: box.x,
                y: box.y,
                width: box.width,
                height: box.height,
            });
        });
    }

    report('正在整理输出页面…', 90);
    for (const page of copiedPages) {
        outDoc.addPage(page);
    }

    report('正在输出 PDF 文件…', 95);
    const outBytes = await outDoc.save();
    report('完成', 100);
    return outBytes;
}
