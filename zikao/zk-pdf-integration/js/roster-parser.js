/**
 * 花名册页面解析规则（与 Java 版 IntegrationPdfLogic 保持一致的判定逻辑）
 *
 * 每页约定：
 *   第 1 行   包含 “毕业生花名册” 或 “花名册”
 *   第 2 行   包含 “专业：<专业代码>-<专业名称>  20xx年...”
 *   倒数第 3 行 包含 “第 xx 页”
 *   倒数第 2 行 包含 “市教育考试机构盖章” 或 “盖章省自考委盖章”
 */

export const PAGE_TITLE_STR = '毕业生花名册';
export const PAGE_TITLE_STR2 = '花名册';

const SEAL_A = '市教育考试机构盖章';
const SEAL_B = '盖章省自考委盖章';
const MAJOR_MARK = '专业：';

/**
 * 从盖章行去掉固定字样，得到学校名称
 * @param {string} line
 * @returns {string}
 */
function extractSchool(line) {
    return line
        .split(SEAL_A).join('')
        .split(SEAL_B).join('')
        .trim();
}

/**
 * 从页码行中提取页码文本
 * @param {string} line
 * @returns {string | null}
 */
function extractPageNum(line) {
    const m = /第\s*([^第页]+?)\s*页/.exec(line);
    if (m) return m[1].trim();
    const parts = line.split('第');
    if (parts.length < 2) return null;
    const p = parts[1].split('页')[0];
    return p ? p.trim() : null;
}

/**
 * 兜底：从页面底部向上找包含“第…页”的行
 * @param {string[]} lines
 */
function findPageLine(lines) {
    for (let i = lines.length - 1; i >= Math.max(0, lines.length - 6); i--) {
        const line = lines[i];
        if (line.includes('第') && line.includes('页')) {
            const num = extractPageNum(line);
            if (num !== null) return { line, num };
        }
    }
    return null;
}

/**
 * 兜底：从页面底部向上找盖章行
 * @param {string[]} lines
 */
function findSealLine(lines) {
    for (let i = lines.length - 1; i >= Math.max(0, lines.length - 6); i--) {
        const line = lines[i];
        if (line.includes(SEAL_A) || line.includes(SEAL_B)) return line.trim();
    }
    return null;
}

/**
 * 解析一页花名册
 * @param {string[]} lines 该页还原出的文字行
 * @param {number} index 0 基页索引
 * @returns {{ subject: object | null, error: string | null }}
 */
export function parseRosterPage(lines, index) {
    const pageNo = index + 1;

    if (!lines || lines.length === 0) {
        return { subject: null, error: `第${pageNo}页内容为空，无法整合！请检查PDF文件！` };
    }

    if (lines.length < 3) {
        return { subject: null, error: `第${pageNo}页内容有误，无法整合！请检查PDF文件！内容过少` };
    }

    const titleLine = lines[0] || '';
    if (!titleLine.includes(PAGE_TITLE_STR) && !titleLine.includes(PAGE_TITLE_STR2)) {
        return {
            subject: null,
            error: `第${pageNo}页内容有误，无法整合！请检查PDF文件！首行不包含“${PAGE_TITLE_STR}”字样！`,
        };
    }

    // ---- 第二行：专业 ----
    const majorLine = lines[1] || '';
    if (!majorLine.includes(MAJOR_MARK)) {
        return {
            subject: null,
            error: `第${pageNo}页内容有误，无法整合！请检查PDF文件！第二行不包含“${MAJOR_MARK}”字样！`,
        };
    }

    // 与 Java 一致：取“专业：”之后、第一个 “20xx年” 之前的内容
    const majorContent = majorLine.slice(majorLine.indexOf(MAJOR_MARK) + MAJOR_MARK.length);
    const codeAndName = majorContent.split(/20\d{2}年/)[0].trim();
    const dashIndex = codeAndName.indexOf('-');
    if (dashIndex <= 0 || dashIndex >= codeAndName.length - 1) {
        return {
            subject: null,
            error: `第${pageNo}页内容有误，无法整合！请检查PDF文件！专业信息不是“专业代码-专业名称”格式！`,
        };
    }
    const subjectCode = codeAndName.slice(0, dashIndex).trim();
    // Java 版用 split("-")[1]（名称中再有 "-" 会被截断），这里取第一个 "-" 之后的全部内容，更稳妥
    const subjectName = codeAndName.slice(dashIndex + 1).trim();
    if (!subjectCode || !subjectName) {
        return {
            subject: null,
            error: `第${pageNo}页内容有误，无法整合！请检查PDF文件！专业代码或专业名称为空！`,
        };
    }

    // ---- 页码行 ----
    let pageLine = lines[lines.length - 3] || '';
    let pageNum = extractPageNum(pageLine);
    if (!pageLine.includes('第') || !pageLine.includes('页') || pageNum === null) {
        const alt = findPageLine(lines);
        if (!alt) {
            return {
                subject: null,
                error: `第${pageNo}页内容有误，无法整合！请检查PDF文件！末行不包含“第xx页”字样！`,
            };
        }
        pageLine = alt.line;
        pageNum = alt.num;
    }

    // ---- 盖章行（倒数第二行） ----
    let sealLine = (lines[lines.length - 2] || '').trim();
    if (!sealLine.includes(SEAL_A) && !sealLine.includes(SEAL_B)) {
        const alt = findSealLine(lines);
        if (!alt) {
            return {
                subject: null,
                error: `第${pageNo}页内容有误，无法整合！请检查PDF文件！倒数第二行不包含“${SEAL_A}”或“${SEAL_B}”字样！`,
            };
        }
        sealLine = alt;
    }
    const school = extractSchool(sealLine);

    const subject = {
        index,
        subjectCode,
        subjectName,
        school,
        pageNum,
        key: `${subjectCode}_${school}_${subjectName}`,
    };
    return { subject, error: null };
}

/**
 * 解析全部页面
 * @param {Array<{ lines: string[] }>} pages
 * @returns {{ subjects: object[], errors: string[] }}
 */
export function parseRosterPages(pages) {
    const subjects = [];
    const errors = [];
    pages.forEach((page, index) => {
        const { subject, error } = parseRosterPage(page.lines || [], index);
        if (error) errors.push(error);
        else if (subject) subjects.push(subject);
    });
    return { subjects, errors };
}
