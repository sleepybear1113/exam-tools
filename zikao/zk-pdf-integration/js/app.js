/**
 * 应用入口：DOM 交互 + 处理流程编排
 *
 * 流程：选择/拖拽 PDF → 检测文字层（判断是否文本型 PDF）→ 校验花名册页
 *      → 章节分组/排序/展开页码 → pdf-lib 生成新 PDF → 下载
 */
import { formatBytes, stripExtension, isPdfFile, isImageFile, nextFrame, downloadBytes } from './utils.js';
import { extractPdfText } from './pdf-text.js';
import { parseRosterPages } from './roster-parser.js';
import { planPages } from './planner.js';
import { buildIntegratedPdf } from './pdf-builder.js';

const MAX_REPEAT = 10;
const MIN_REPEAT = 1;
const MIN_TEXT_CHARS = 20; // 低于该字符数视为扫描件/图片型 PDF

const $ = (id) => document.getElementById(id);

const state = {
    pdfFile: null,
    sigFile: null,
    sigObjectUrl: null,
    processing: false,
    outputBytes: null,
    outputFilename: '',
};

// ------------------------------ 元素引用 ------------------------------
const els = {
    pdfDropzone: $('pdf-dropzone'),
    pdfInput: $('pdf-input'),
    pdfFileCard: $('pdf-file'),
    pdfName: $('pdf-name'),
    pdfSize: $('pdf-size'),
    pdfRemove: $('pdf-remove'),
    pdfError: $('pdf-error'),

    sigDropzone: $('sig-dropzone'),
    sigInput: $('sig-input'),
    sigCard: $('sig-file'),
    sigPreview: $('sig-preview'),
    sigName: $('sig-name'),
    sigSize: $('sig-size'),
    sigRemove: $('sig-remove'),
    sigError: $('sig-error'),

    sortCode: $('sort-code'),
    nMinus: $('n-minus'),
    nPlus: $('n-plus'),
    nInput: $('n-input'),
    nError: $('n-error'),

    runBtn: $('run-btn'),
    status: $('status'),
    statusText: $('status-text'),
    statusPercent: $('status-percent'),
    progressFill: $('progress-fill'),

    resultEmpty: $('result-empty'),
    resultFatal: $('result-fatal'),
    fatalMessage: $('fatal-message'),
    fatalDetails: $('fatal-details'),
    result: $('result'),
    statOriginal: $('stat-original'),
    statNew: $('stat-new'),
    statChapters: $('stat-chapters'),
    resultErrors: $('result-errors'),
    errorsTitle: $('errors-title'),
    errorsList: $('errors-list'),
    chaptersBody: $('chapters-body'),
    chaptersNote: $('chapters-note'),
    downloadBtn: $('download-btn'),
    downloadLabel: $('download-label'),
};

// ------------------------------ 通用提示 ------------------------------
function showFieldError(el, message) {
    if (!message) {
        el.textContent = '';
        el.classList.add('hidden');
        return;
    }
    el.textContent = message;
    el.classList.remove('hidden');
}

function validateRepeatCount() {
    const raw = els.nInput.value.trim();
    if (!/^\d+$/.test(raw)) {
        showFieldError(els.nError, `重复次数请输入 ${MIN_REPEAT}–${MAX_REPEAT} 之间的整数。`);
        els.nInput.focus();
        return null;
    }
    const n = Number(raw);
    if (!Number.isInteger(n) || n < MIN_REPEAT || n > MAX_REPEAT) {
        showFieldError(els.nError, `重复次数请输入 ${MIN_REPEAT}–${MAX_REPEAT} 之间的整数。`);
        els.nInput.focus();
        return null;
    }
    showFieldError(els.nError, '');
    return n;
}

function updateRunButton() {
    els.runBtn.disabled = state.processing || !state.pdfFile;
}

function setProcessing(busy) {
    state.processing = busy;
    els.runBtn.classList.toggle('is-busy', busy);
    els.runBtn.querySelector('.btn-label').textContent = busy ? '正在处理…' : '开始处理';
    els.runBtn.querySelector('.btn-spinner').classList.toggle('hidden', !busy);
    updateRunButton();
}

function setStatus(text, percent, mode = 'info') {
    els.status.classList.remove('hidden', 'is-success', 'is-error');
    if (mode === 'success') els.status.classList.add('is-success');
    if (mode === 'error') els.status.classList.add('is-error');
    els.statusText.textContent = text;
    const p = Math.max(0, Math.min(100, Math.round(percent)));
    els.progressFill.style.width = `${p}%`;
    els.statusPercent.textContent = mode === 'info' ? `${p}%` : '';
}

function clearStatus() {
    els.status.classList.add('hidden');
    els.status.classList.remove('is-success', 'is-error');
    els.progressFill.style.width = '0%';
    els.statusText.textContent = '';
    els.statusPercent.textContent = '';
}

function resetResult() {
    state.outputBytes = null;
    state.outputFilename = '';
    els.result.classList.add('hidden');
    els.resultEmpty.classList.remove('hidden');
    els.resultFatal.classList.add('hidden');
    els.fatalMessage.textContent = '';
    els.fatalDetails.innerHTML = '';
    els.fatalDetails.classList.add('hidden');
    els.resultErrors.classList.add('hidden');
    els.errorsList.innerHTML = '';
    els.chaptersBody.innerHTML = '';
    clearStatus();
}

// 选项（排序方式 / 重复次数）变化后，旧的处理结果不再对应当前选项，清空以避免下载到过期文件
function invalidateOutput() {
    if (state.processing || !state.outputBytes) return;
    resetResult();
}

function showFatal(message, details = []) {
    els.resultEmpty.classList.add('hidden');
    els.result.classList.add('hidden');
    els.resultFatal.classList.remove('hidden');
    els.fatalMessage.textContent = message;

    els.fatalDetails.innerHTML = '';
    if (details.length) {
        for (const item of details.slice(0, 30)) {
            const li = document.createElement('li');
            li.textContent = item;
            els.fatalDetails.appendChild(li);
        }
        if (details.length > 30) {
            const li = document.createElement('li');
            li.textContent = `……另有 ${details.length - 30} 项问题未显示`;
            els.fatalDetails.appendChild(li);
        }
        els.fatalDetails.classList.remove('hidden');
    } else {
        els.fatalDetails.classList.add('hidden');
    }

    // 左侧状态条同步提示为失败态
    els.status.classList.remove('hidden', 'is-success');
    els.status.classList.add('is-error');
    els.statusText.textContent = '处理失败，请查看右侧提示';
    els.progressFill.style.width = '100%';
    els.statusPercent.textContent = '';
}

// ------------------------------ 文件选择 ------------------------------
function handlePdfFile(file) {
    if (state.processing || !file) return;
    showFieldError(els.pdfError, '');

    if (!isPdfFile(file)) {
        showFieldError(els.pdfError, '仅支持 PDF 文件，请选择 .pdf 格式的花名册。');
        return;
    }
    if (file.size === 0) {
        showFieldError(els.pdfError, '文件内容为空，请重新选择。');
        return;
    }

    state.pdfFile = file;
    els.pdfName.textContent = file.name;
    els.pdfSize.textContent = `${formatBytes(file.size)} · 准备就绪`;
    els.pdfDropzone.classList.add('hidden');
    els.pdfFileCard.classList.remove('hidden');

    resetResult();
    updateRunButton();
}

function clearPdfFile() {
    if (state.processing) return;
    state.pdfFile = null;
    els.pdfInput.value = '';
    els.pdfFileCard.classList.add('hidden');
    els.pdfDropzone.classList.remove('hidden');
    showFieldError(els.pdfError, '');
    resetResult();
    updateRunButton();
}

function revokeSigUrl() {
    if (state.sigObjectUrl) {
        URL.revokeObjectURL(state.sigObjectUrl);
        state.sigObjectUrl = null;
    }
}

function clearSignature(silent = true) {
    if (state.processing) return;
    if (state.outputBytes) resetResult();
    revokeSigUrl();
    state.sigFile = null;
    els.sigInput.value = '';
    els.sigPreview.removeAttribute('src');
    els.sigCard.classList.add('hidden');
    els.sigDropzone.classList.remove('hidden');
    if (!silent) showFieldError(els.sigError, '');
}

function handleSigFile(file) {
    if (state.processing || !file) return;
    showFieldError(els.sigError, '');

    if (!isImageFile(file)) {
        showFieldError(els.sigError, '签名文件需为图片格式（PNG / JPG / GIF / BMP / WebP）。');
        return;
    }
    if (file.size === 0) {
        showFieldError(els.sigError, '签名图片内容为空，请重新选择。');
        return;
    }
    if (state.outputBytes) resetResult();

    revokeSigUrl();
    const url = URL.createObjectURL(file);
    state.sigObjectUrl = url;
    state.sigFile = file;
    els.sigPreview.src = url;
    els.sigName.textContent = file.name;
    els.sigSize.textContent = formatBytes(file.size);
    els.sigCard.classList.remove('hidden');
    els.sigDropzone.classList.add('hidden');

    els.sigPreview.onerror = () => {
        if (state.sigFile === file) {
            clearSignature(true);
            showFieldError(els.sigError, '该图片无法在浏览器中预览，请更换为常见的 PNG / JPG 图片。');
        }
    };
}

// ------------------------------ 拖拽 & 点击绑定 ------------------------------
/**
 * @param {HTMLElement} zone
 * @param {HTMLInputElement} input
 * @param {(file: File) => void} onFile
 */
function bindDropzone(zone, input, onFile) {
    const prevent = (e) => {
        e.preventDefault();
        e.stopPropagation();
    };

    zone.addEventListener('click', (e) => {
        e.preventDefault();
        if (state.processing) return;
        input.click();
    });

    zone.addEventListener('keydown', (e) => {
        if (e.key === 'Enter' || e.key === ' ') {
            e.preventDefault();
            if (state.processing) return;
            input.click();
        }
    });

    zone.addEventListener('dragenter', (e) => {
        prevent(e);
        if (!state.processing) zone.classList.add('drag-over');
    });

    zone.addEventListener('dragover', (e) => {
        prevent(e);
        if (!state.processing) {
            zone.classList.add('drag-over');
            if (e.dataTransfer) e.dataTransfer.dropEffect = 'copy';
        }
    });

    zone.addEventListener('dragleave', (e) => {
        prevent(e);
        if (!zone.contains(e.relatedTarget)) zone.classList.remove('drag-over');
    });

    zone.addEventListener('drop', (e) => {
        prevent(e);
        zone.classList.remove('drag-over');
        if (state.processing) return;
        const files = e.dataTransfer && e.dataTransfer.files;
        if (files && files.length) {
            onFile(files[0]);
        }
    });

    input.addEventListener('change', () => {
        const file = input.files && input.files[0];
        input.value = ''; // 允许重复选择同一个文件
        if (file) onFile(file);
    });
}

// 防止文件拖到页面其他位置时浏览器直接打开文件
window.addEventListener('dragover', (e) => e.preventDefault());
window.addEventListener('drop', (e) => e.preventDefault());

// ------------------------------ 数字步进 ------------------------------
function stepRepeat(delta) {
    if (state.processing) return;
    const current = Number.parseInt(els.nInput.value, 10);
    const base = Number.isFinite(current) ? current : 3;
    const next = Math.min(MAX_REPEAT, Math.max(MIN_REPEAT, base + delta));
    els.nInput.value = String(next);
    showFieldError(els.nError, '');
    invalidateOutput();
}

// ------------------------------ 结果渲染 ------------------------------
function renderResult({ originalPages, newPages, chapters, errors, outputBytes, filename }) {
    els.statOriginal.textContent = String(originalPages);
    els.statNew.textContent = String(newPages);
    els.statChapters.textContent = String(chapters.length);

    // 警告列表
    if (errors && errors.length) {
        els.errorsTitle.textContent = `以下 ${errors.length} 个页面未通过校验，已跳过：`;
        els.errorsList.innerHTML = '';
        for (const msg of errors.slice(0, 50)) {
            const li = document.createElement('li');
            li.textContent = msg;
            els.errorsList.appendChild(li);
        }
        if (errors.length > 50) {
            const li = document.createElement('li');
            li.textContent = `……另有 ${errors.length - 50} 项问题未显示`;
            els.errorsList.appendChild(li);
        }
        els.resultErrors.classList.remove('hidden');
    } else {
        els.resultErrors.classList.add('hidden');
    }

    // 章节表
    els.chaptersBody.innerHTML = '';
    chapters.forEach((c, i) => {
        const tr = document.createElement('tr');

        const tdIndex = document.createElement('td');
        tdIndex.className = 'col-index';
        tdIndex.textContent = String(i + 1);

        const tdCode = document.createElement('td');
        tdCode.className = 'cell-code';
        tdCode.textContent = c.subjectCode;

        const tdName = document.createElement('td');
        tdName.className = 'cell-name';
        tdName.textContent = c.subjectName;

        const tdSchool = document.createElement('td');
        tdSchool.className = 'cell-school';
        tdSchool.textContent = c.school || '—';

        const tdPages = document.createElement('td');
        tdPages.className = 'cell-pages';
        const p1 = c.startIndex + 1;
        const p2 = c.endIndex + 1;
        tdPages.textContent = p1 === p2 ? `第 ${p1} 页` : `第 ${p1}–${p2} 页`;

        const tdCopies = document.createElement('td');
        tdCopies.className = 'cell-copies';
        const badge = document.createElement('span');
        badge.className = 'badge-copies';
        badge.textContent = `× ${c.copies}`;
        tdCopies.appendChild(badge);

        tr.append(tdIndex, tdCode, tdName, tdSchool, tdPages, tdCopies);
        els.chaptersBody.appendChild(tr);
    });

    const copies = chapters[0] ? chapters[0].copies : 1;
    els.chaptersNote.textContent = `共 ${chapters.length} 个专业 · 每个专业重复 ${copies} 次`;

    // 下载按钮
    els.downloadLabel.textContent = `下载处理后的 PDF（${formatBytes(outputBytes.length)}）`;
    state.outputBytes = outputBytes;
    state.outputFilename = filename;

    els.resultEmpty.classList.add('hidden');
    els.resultFatal.classList.add('hidden');
    els.result.classList.remove('hidden');
}

function formatError(err) {
    const name = (err && err.name) || '';
    const message = (err && err.message) || String(err || '未知错误');

    if (name === 'PasswordException' || (/password/i.test(message) && /encrypt/i.test(message))) {
        return '该 PDF 已加密，需要密码才能打开，暂不支持处理。';
    }
    if (name === 'InvalidPDFException' || /invalid pdf/i.test(message)) {
        return '文件不是有效的 PDF，或者文件已损坏，无法解析。';
    }
    if (/encrypted/i.test(message)) {
        return '该 PDF 已加密，暂不支持处理。';
    }
    return `处理失败：${message}`;
}

// ------------------------------ 主流程 ------------------------------
async function handleRun() {
    if (state.processing || !state.pdfFile) return;

    const repeat = validateRepeatCount();
    if (repeat === null) return;

    const sortByCode = els.sortCode.checked;

    resetResult();
    setProcessing(true);
    setStatus('正在读取 PDF 文件…', 3);
    await nextFrame();

    try {
        const fileBytes = new Uint8Array(await state.pdfFile.arrayBuffer());

        // 1. 提取文字层并判断是否文本型 PDF
        const extracted = await extractPdfText(fileBytes, {
            onProgress: (page, total) => {
                const percent = 8 + Math.round((page / total) * 30);
                setStatus(`正在检测文字层并提取文本（${page}/${total} 页）…`, percent);
            },
        });

        if (extracted.totalChars < MIN_TEXT_CHARS) {
            showFatal(
                `已读取 ${extracted.pageCount} 页，但仅提取到 ${extracted.totalChars} 个字符，判断该文件为扫描件或图片型 PDF（没有可用的文字层），无法自动识别花名册内容。` +
                '请上传带文字层的电子版 PDF（能用鼠标选中文字的版本）。'
            );
            return;
        }

        setStatus(
            `文字层检测通过（${extracted.pageCount} 页，${extracted.totalChars} 个字符），正在校验花名册内容…`,
            44
        );
        await nextFrame();

        // 2. 校验并解析每页
        const { subjects, errors } = parseRosterPages(extracted.pages);

        if (!subjects.length) {
            showFatal(
                '未识别到任何符合花名册格式的页面（需包含“毕业生花名册/花名册”标题、“专业：代码-名称”及盖章行），无法整合。',
                errors
            );
            return;
        }

        // 3. 章节分组、排序、按次数展开页码
        const planned = planPages(subjects, repeat, sortByCode);
        if (!planned.pageIndexes.length) {
            showFatal('没有可输出的页面，无法生成 PDF。');
            return;
        }

        setStatus(
            `已识别 ${planned.chapters.length} 个专业章节，正在生成整合 PDF（共 ${planned.pageIndexes.length} 页）…`,
            54
        );
        await nextFrame();

        // 4. 生成新 PDF
        const outBytes = await buildIntegratedPdf(fileBytes, planned.pageIndexes, state.sigFile, {
            pageAnchors: extracted.pages,
            onProgress: (stage, percent) => {
                if (typeof percent === 'number') setStatus(stage, percent);
            },
        });

        const filename = `${stripExtension(state.pdfFile.name)}-重排整合.pdf`;
        renderResult({
            originalPages: extracted.pageCount,
            newPages: planned.pageIndexes.length,
            chapters: planned.chapters,
            errors,
            outputBytes: outBytes,
            filename,
        });
        setStatus(`处理完成：${extracted.pageCount} 页 → ${planned.pageIndexes.length} 页`, 100, 'success');

        if (window.matchMedia('(max-width: 920px)').matches) {
            els.result.closest('.card').scrollIntoView({ behavior: 'smooth', block: 'nearest' });
        }
    } catch (err) {
        console.error('[zk-pdf] 处理失败', err);
        showFatal(formatError(err));
    } finally {
        setProcessing(false);
    }
}

// ------------------------------ 事件绑定 ------------------------------
bindDropzone(els.pdfDropzone, els.pdfInput, handlePdfFile);
bindDropzone(els.sigDropzone, els.sigInput, handleSigFile);

els.pdfRemove.addEventListener('click', clearPdfFile);
els.sigRemove.addEventListener('click', () => clearSignature(false));

els.nMinus.addEventListener('click', () => stepRepeat(-1));
els.nPlus.addEventListener('click', () => stepRepeat(1));
els.nInput.addEventListener('input', () => {
    showFieldError(els.nError, '');
    invalidateOutput();
});
els.nInput.addEventListener('blur', () => {
    const n = Number.parseInt(els.nInput.value, 10);
    if (Number.isFinite(n)) {
        els.nInput.value = String(Math.min(MAX_REPEAT, Math.max(MIN_REPEAT, n)));
    }
});
for (const radio of document.querySelectorAll('input[name="sort"]')) {
    radio.addEventListener('change', invalidateOutput);
}

els.runBtn.addEventListener('click', handleRun);

els.downloadBtn.addEventListener('click', () => {
    if (!state.outputBytes || !state.outputFilename) return;
    downloadBytes(state.outputBytes, state.outputFilename);
});
