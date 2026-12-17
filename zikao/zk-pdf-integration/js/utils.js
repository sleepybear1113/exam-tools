/**
 * 通用工具函数（无第三方依赖）
 */

/**
 * 将字节数格式化为可读文本
 * @param {number} bytes
 * @returns {string}
 */
export function formatBytes(bytes) {
    if (!Number.isFinite(bytes) || bytes <= 0) return '0 B';
    const units = ['B', 'KB', 'MB', 'GB'];
    let value = bytes;
    let i = 0;
    while (value >= 1024 && i < units.length - 1) {
        value /= 1024;
        i++;
    }
    const digits = value >= 100 || i === 0 ? 0 : value >= 10 ? 1 : 2;
    return `${value.toFixed(digits)} ${units[i]}`;
}

/**
 * 去掉文件扩展名
 * @param {string} filename
 * @returns {string}
 */
export function stripExtension(filename) {
    return filename.replace(/\.[^./\\]+$/, '');
}

/**
 * 判断是否为 PDF 文件
 * @param {File} file
 * @returns {boolean}
 */
export function isPdfFile(file) {
    if (!file) return false;
    return /\.pdf$/i.test(file.name) || file.type === 'application/pdf';
}

/**
 * 判断是否为图片文件
 * @param {File} file
 * @returns {boolean}
 */
export function isImageFile(file) {
    if (!file) return false;
    return (file.type && file.type.startsWith('image/')) || /\.(png|jpe?g|gif|bmp|webp)$/i.test(file.name);
}

/**
 * 等待浏览器完成一次渲染，避免同步计算把“处理中”状态卡住
 * @returns {Promise<void>}
 */
export function nextFrame() {
    return new Promise((resolve) => requestAnimationFrame(() => resolve()));
}

/**
 * 触发浏览器下载
 * @param {Uint8Array} bytes
 * @param {string} filename
 * @param {string} [mime]
 */
export function downloadBytes(bytes, filename, mime = 'application/pdf') {
    const blob = new Blob([bytes], { type: mime });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    a.rel = 'noopener';
    document.body.appendChild(a);
    a.click();
    a.remove();
    // 给浏览器留出开始下载的时间后回收
    setTimeout(() => URL.revokeObjectURL(url), 60_000);
}
