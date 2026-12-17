/**
 * 选考学考考点安排表 —— 配置（日程、科目、考点、列名）。
 * 后续如需按同一份考务数据统计其他表格，可在此扩展字段定义，不改动解析与导出逻辑。
 */
(function (root, factory) {
    const api = factory();
    if (typeof module === "object" && module.exports) module.exports = api;
    root.XkConfig = api;
})(typeof window !== "undefined" ? window : globalThis, function () {
    "use strict";

    const ROOM_SIZE = 30;

    /** 考务数据中每个科目的列定义（fieldKey 为数据列后缀） */
    const FIELD_DEFS = [
        { key: "wl", label: "物理", kdCol: "KD_WL", kcCol: "KC_WL", kszlCol: "KSZL_WL" },
        { key: "zz", label: "政治", kdCol: "KD_ZZ", kcCol: "KC_ZZ", kszlCol: "KSZL_ZZ" },
        { key: "hx", label: "化学", kdCol: "KD_HX", kcCol: "KC_HX", kszlCol: "KSZL_HX" },
        { key: "js", label: "技术", kdCol: "KD_JS", kcCol: "KC_JS", kszlCol: "KSZL_JS" },
        { key: "ls", label: "历史", kdCol: "KD_LS", kcCol: "KC_LS", kszlCol: "KSZL_LS" },
        { key: "sw", label: "生物", kdCol: "KD_SW", kcCol: "KC_SW", kszlCol: "KSZL_SW" },
        { key: "dl", label: "地理", kdCol: "KD_DL", kcCol: "KC_DL", kszlCol: "KSZL_DL" },
        { key: "yy", label: "外语", kdCol: "KD_YY", kcCol: "KC_YY", kszlCol: "KSZL_YY" }
    ];

    /** 三张安排表（与 2026 模板一致），sheetName 同时用作导出的工作表名 */
    const SCHEDULE = [
        {
            key: "day1",
            sheetName: "1月6日选考",
            layout: "four",
            defaultDateLabel: "1月6日 选考",
            periods: [
                {
                    label: "上午",
                    subjects: [
                        { key: "wl", fieldKey: "wl", name: "物理", headerName: "物理", time: "8:00-9:30", kszl: "选考" },
                        { key: "zz", fieldKey: "zz", name: "政治", headerName: "政治", time: "10:30-12:00", kszl: "选考" }
                    ]
                },
                {
                    label: "下午",
                    subjects: [
                        { key: "hx", fieldKey: "hx", name: "化学", headerName: "化学", time: "13:30-15:00", kszl: "选考" },
                        { key: "js", fieldKey: "js", name: "技术", headerName: "技术", time: "16:00-17:30", kszl: "选考" }
                    ]
                }
            ]
        },
        {
            key: "day2",
            sheetName: "1月7日选考",
            layout: "three",
            defaultDateLabel: "1月7日 选考",
            periods: [
                {
                    label: "上午",
                    subjects: [
                        { key: "ls", fieldKey: "ls", name: "历史", headerName: "历史", time: "8:00-9:30", kszl: "选考" },
                        { key: "sw", fieldKey: "sw", name: "生物", headerName: "生物", time: "10:30-12:00", kszl: "选考" }
                    ]
                },
                {
                    label: "下午",
                    subjects: [
                        { key: "dl", fieldKey: "dl", name: "地理", headerName: "地理", time: "13:30-15:00", kszl: "选考" }
                    ]
                }
            ]
        },
        {
            key: "day3",
            sheetName: "1月8日外语学考",
            layout: "compact",
            defaultDateLabel: "1月8日",
            periods: [
                {
                    label: "上午 外语",
                    subjects: [
                        { key: "yy", fieldKey: "yy", name: "外语", headerName: "外语", time: "9:00-11:00", kszl: "高考", isForeign: true }
                    ]
                },
                {
                    label: "下午  学考",
                    subjects: [
                        { key: "wl_xk", fieldKey: "wl", name: "学考物理", headerName: "(学)物理", time: "13:30-14:30", kszl: "学考" },
                        { key: "zz_xk", fieldKey: "zz", name: "学考政治", headerName: "(学)政治", time: "16:00-17:00", kszl: "学考" }
                    ]
                }
            ]
        }
    ];

    /** 市本级 9 个考点，顺序与 2026 模板一致；templateName 仅作映射缺失时的兜底 */
    const CITY_VENUES = [
        { code: "043601", templateName: "嘉兴市第一中学" },
        { code: "043602", templateName: "秀州中学" },
        { code: "043603", templateName: "嘉兴市第三中学" },
        { code: "043604", templateName: "嘉兴市第四高级中学" },
        { code: "043605", templateName: "嘉兴市第五高级中学" },
        { code: "043606", templateName: "北京师范大学附属嘉兴南湖高级中学" },
        { code: "043610", templateName: "嘉兴高级中学" },
        { code: "043613", templateName: "嘉兴市秀水高级中学" },
        { code: "043620", templateName: "清华附中嘉兴实验高级中学" }
    ];

    /** 县区顺序（36 市本级为市本级合计，其余为县区合计行） */
    const COUNTY_ORDER = ["36", "38", "39", "40", "41", "42"];

    const COUNTY_FALLBACK_NAMES = {
        "36": "市本级",
        "38": "嘉善县",
        "39": "平湖市",
        "40": "海宁市",
        "41": "海盐县",
        "42": "桐乡市"
    };

    /** WYYZ 外语语种代码 */
    const WYYZ_LABELS = {
        "1": "英语",
        "2": "俄语",
        "3": "日语",
        "4": "德语",
        "5": "法语",
        "6": "西班牙语"
    };

    /** 导出 Excel 时对过长考点名称的换行（与 2026 模板一致） */
    const EXPORT_NAME_WRAPS = {
        "北京师范大学附属嘉兴南湖高级中学": "北京师范大学附属\n嘉兴南湖高级中学"
    };

    const REQUIRED_COLUMNS = ["BMXH"].concat(
        FIELD_DEFS.reduce(function (cols, f) {
            cols.push(f.kdCol, f.kcCol, f.kszlCol);
            return cols;
        }, []),
        ["WYYZ"]
    );

    /** 把一个日程块内的科目展平，并补充表头文字（如“物理(8:00-9:30)”“(学)物理(13:30-14:30)”） */
    function flattenSubjects(block) {
        const out = [];
        block.periods.forEach(function (period) {
            period.subjects.forEach(function (s) {
                out.push(Object.assign({}, s, {
                    fieldKey: s.fieldKey || s.key,
                    headerText: (s.headerName || s.name) + "(" + s.time + ")"
                }));
            });
        });
        return out;
    }

    function defaultExamYear(now) {
        const d = now || new Date();
        const y = d.getFullYear();
        return d.getMonth() >= 6 ? y + 1 : y;
    }

    function guessYearFromFileName(fileName) {
        const m = /(20\d{2})\s*年/.exec(String(fileName || ""));
        return m ? Number(m[1]) : null;
    }

    function buildDefaultMeta(fileName) {
        const year = guessYearFromFileName(fileName) || defaultExamYear();
        return {
            title: year + "年1月6-8日嘉兴市选考学考考点安排表",
            dateLabels: {
                day1: "1月6日 选考",
                day2: "1月7日 选考",
                day3: "1月8日"
            }
        };
    }

    return {
        ROOM_SIZE: ROOM_SIZE,
        FIELD_DEFS: FIELD_DEFS,
        SCHEDULE: SCHEDULE,
        CITY_VENUES: CITY_VENUES,
        COUNTY_ORDER: COUNTY_ORDER,
        COUNTY_FALLBACK_NAMES: COUNTY_FALLBACK_NAMES,
        WYYZ_LABELS: WYYZ_LABELS,
        EXPORT_NAME_WRAPS: EXPORT_NAME_WRAPS,
        REQUIRED_COLUMNS: REQUIRED_COLUMNS,
        flattenSubjects: flattenSubjects,
        defaultExamYear: defaultExamYear,
        guessYearFromFileName: guessYearFromFileName,
        buildDefaultMeta: buildDefaultMeta
    };
});
