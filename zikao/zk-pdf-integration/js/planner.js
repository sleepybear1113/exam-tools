/**
 * 章节编排：连续分组 + 排序 + 按重复次数展开页码序列
 */

/**
 * 等价于 Java String.compareTo 的 UTF-16 码元比较（不能用 localeCompare）
 * @param {string} a
 * @param {string} b
 * @returns {number}
 */
function compareCodeUnits(a, b) {
    const sa = a == null ? '' : String(a);
    const sb = b == null ? '' : String(b);
    if (sa === sb) return 0;
    return sa < sb ? -1 : 1;
}

/**
 * 按 专业代码 -> 学校 -> 专业名称 排序
 * @param {object} a
 * @param {object} b
 */
function compareChapters(a, b) {
    return compareCodeUnits(a.subjectCode, b.subjectCode)
        || compareCodeUnits(a.school, b.school)
        || compareCodeUnits(a.subjectName, b.subjectName);
}

/**
 * @param {Array<{index:number, subjectCode:string, subjectName:string, school:string}>} subjects 按 PDF 页顺序排好的有效页
 * @param {number} repeatCount 每个章节重复次数（>=1）
 * @param {boolean} sortByCode 是否按专业代码排序
 * @returns {{ chapters: Array<{subjectCode:string, subjectName:string, school:string, startIndex:number, endIndex:number, pageCount:number, copies:number}>, pageIndexes: number[] }}
 */
export function planPages(subjects, repeatCount, sortByCode) {
    const chapters = [];

    // 连续且 key 相同的页归为一个章节；遇到中间被校验跳过的页（索引不连续）也断开，
    // 否则按 startIndex~endIndex 展开时会把未通过校验的页重新带进输出。
    for (const s of subjects) {
        const last = chapters[chapters.length - 1];
        const sameChapter = last
            && last.subjectCode === s.subjectCode
            && last.school === s.school
            && last.subjectName === s.subjectName
            && last.endIndex + 1 === s.index;
        if (!sameChapter) {
            chapters.push({
                subjectCode: s.subjectCode,
                subjectName: s.subjectName,
                school: s.school,
                startIndex: s.index,
                endIndex: s.index,
            });
        } else {
            last.endIndex = s.index;
        }
    }

    if (sortByCode) {
        chapters.sort(compareChapters);
    }

    /** @type {number[]} */
    const pageIndexes = [];
    for (const c of chapters) {
        for (let n = 0; n < repeatCount; n++) {
            for (let j = c.startIndex; j <= c.endIndex; j++) {
                pageIndexes.push(j);
            }
        }
        c.pageCount = c.endIndex - c.startIndex + 1;
        c.copies = repeatCount;
    }

    return { chapters, pageIndexes };
}
