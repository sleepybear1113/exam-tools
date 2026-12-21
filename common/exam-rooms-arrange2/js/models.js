(function (root, factory) {
    const api = factory(root);
    if (typeof module === 'object' && module.exports) module.exports = api;
    root.Era2 = Object.assign(root.Era2 || {}, api);
})(typeof globalThis !== 'undefined' ? globalThis : this, function (root) {
    'use strict';

    const DEFAULTS = {
        maxRooms: 100,
        roomNoLength: 3
    };

    const PHOTO_CHECKLIST_LAYOUTS = {
        '5x6': {key: '5x6', cols: 5, rows: 6, perPage: 30, label: '5列×6行（30人）'},
        '4x5': {key: '4x5', cols: 4, rows: 5, perPage: 20, label: '4列×5行（20人）'},
        '5x5': {key: '5x5', cols: 5, rows: 5, perPage: 25, label: '5列×5行（25人）'},
        '5x7': {key: '5x7', cols: 5, rows: 7, perPage: 35, label: '5列×7行（35人）'}
    };

    const PLAIN_CHECKLIST_PER_PAGE = [20, 25, 30, 35];
    const PLAIN_CHECKLIST_DEFAULT = 30;

    const DESK_LAYOUTS = {
        '30': {key: '30', cols: 3, rows: 10, perPage: 30, label: '3列×10行（30人）'},
        '25': {key: '25', cols: 5, rows: 5, perPage: 25, label: '5列×5行（25人）'},
        '20': {key: '20', cols: 4, rows: 5, perPage: 20, label: '4列×5行（20人）'},
        '15': {key: '15', cols: 3, rows: 5, perPage: 15, label: '3列×5行（15人）'},
        '10': {key: '10', cols: 1, rows: 10, perPage: 10, label: '1列×10行（10人）'},
        '15x1': {key: '15x1', cols: 1, rows: 15, perPage: 15, label: '1列×15行（15人）'},
        '18': {key: '18', cols: 1, rows: 18, perPage: 18, label: '1列×18行（18人）'},
        '20x1': {key: '20x1', cols: 1, rows: 20, perPage: 20, label: '1列×20行（20人）'},
        '2x10': {key: '2x10', cols: 2, rows: 10, perPage: 20, label: '2列×10行（20人）'},
        '2x15': {key: '2x15', cols: 2, rows: 15, perPage: 30, label: '2列×15行（30人）'},
        '2x18': {key: '2x18', cols: 2, rows: 18, perPage: 36, label: '2列×18行（36人）'},
        '2x20': {key: '2x20', cols: 2, rows: 20, perPage: 40, label: '2列×20行（40人）'}
    };

    const DESK_LAYOUT_LIST = [
        DESK_LAYOUTS['30'], DESK_LAYOUTS['25'], DESK_LAYOUTS['20'],
        DESK_LAYOUTS['15'], DESK_LAYOUTS['10'], DESK_LAYOUTS['15x1'],
        DESK_LAYOUTS['18'], DESK_LAYOUTS['20x1'],
        DESK_LAYOUTS['2x10'], DESK_LAYOUTS['2x15'], DESK_LAYOUTS['2x18'], DESK_LAYOUTS['2x20']
    ];

    const TICKET_FORCE_SINGLE_SUBJECT_THRESHOLD = 4;

    const MERGED_ROOM_MODES = {
        merged: 'merged',
        splitContinuous: 'split-continuous',
        splitRenumber: 'split-renumber'
    };

    const MERGED_ROOM_MODE_OPTIONS = [
        {key: 'merged', label: '合并打印（整个试场一张）'},
        {key: 'split-continuous', label: '拆分打印·座位号延续原号'},
        {key: 'split-renumber', label: '拆分打印·各类座位号从1重排'}
    ];

    const STUDENT_HEADERS = {
        name: '姓名',
        ksh: '准考证号',
        idCard: '身份证号',
        className: '班级',
        typeId: '类别代码',
        schoolId: '考点代码',
        roomNo: '试场号',
        seatNo: '座位号'
    };

    const ROOM_HEADERS = {
        schoolId: '考点代码',
        schoolName: '考点名称',
        schoolAddress: '考点地址',
        typeId: '类别代码',
        typeName: '类别名称',
        time: '考试时间',
        maxRooms: '最大试场数',
        roomNoLength: '试场号长度',
        capacity: '容纳人数',
        mergeTag: '合并试场',
        remark: '备注'
    };

    const NOTICE_HEADER = '准考证考生必读';
    const SPLIT_MARKER = '!分割列!';

    function toText(v) {
        if (v === null || v === undefined) return '';
        return String(v).replace(/\u00a0/g, ' ').trim();
    }

    function isPlaceholder(v) {
        const s = toText(v);
        return s.length >= 2 && s.charAt(0) === '#' && s.charAt(s.length - 1) === '#';
    }

    function cleanCell(v) {
        return isPlaceholder(v) ? '' : toText(v);
    }

    function normalizeIdCard(v) {
        return toText(v).toUpperCase();
    }

    function deriveSex(idCard) {
        const s = toText(idCard);
        if (s.length < 2) return '未知';
        const ch = s.charAt(s.length - 2);
        if (!/^[0-9]$/.test(ch)) return '未知';
        return (parseInt(ch, 10) % 2 === 1) ? '男' : '女';
    }

    function makePersonKey(ksh, name) {
        return toText(ksh) + '\u0001' + toText(name);
    }

    /**
     * 非负整数解析。
     * @returns {{ok:boolean, value:number|null, empty:boolean}}
     */
    function parseNonNegativeInt(v) {
        const s = toText(v);
        if (s === '') return {ok: true, value: null, empty: true};
        if (!/^\d+$/.test(s)) return {ok: false, value: null, empty: false};
        const n = Number(s);
        if (!Number.isSafeInteger(n) || n < 0) return {ok: false, value: null, empty: false};
        return {ok: true, value: n, empty: false};
    }

    function colIndexToLetter(index) {
        let n = Number(index);
        if (!Number.isInteger(n) || n < 0) return '';
        let s = '';
        while (n >= 0) {
            s = String.fromCharCode((n % 26) + 65) + s;
            n = Math.floor(n / 26) - 1;
        }
        return s;
    }

    function colLetterToIndex(letters) {
        const s = String(letters || '').toUpperCase();
        if (!/^[A-Z]+$/.test(s)) return -1;
        let n = 0;
        for (let i = 0; i < s.length; i++) n = n * 26 + (s.charCodeAt(i) - 64);
        return n - 1;
    }

    function compareText(a, b) {
        const sa = toText(a);
        const sb = toText(b);
        return sa.localeCompare(sb, 'zh-CN', {numeric: true, sensitivity: 'base'});
    }

    /**
     * 班级排序：纯数字优先按数值升序；非数字非空按中文排序；空值最后。
     */
    function compareClass(a, b) {
        const sa = toText(a);
        const sb = toText(b);
        const ea = sa === '';
        const eb = sb === '';
        if (ea && eb) return 0;
        if (ea) return 1;
        if (eb) return -1;
        const na = /^\d+$/.test(sa);
        const nb = /^\d+$/.test(sb);
        if (na && nb) {
            const d = Number(sa) - Number(sb);
            if (d !== 0) return d;
            return compareText(sa, sb);
        }
        if (na !== nb) return na ? -1 : 1;
        return compareText(sa, sb);
    }

    function comparePersonByKey(key, a, b) {
        switch (key) {
            case 'className':
                return compareClass(a.className, b.className);
            case 'ksh':
                return compareText(a.ksh, b.ksh);
            case 'name':
                return compareText(a.name, b.name);
            case 'idCard':
                return compareText(a.idCard, b.idCard);
            default:
                return 0;
        }
    }

    function sortPeople(people, primaryKey, secondaryKey) {
        const list = (people || []).slice();
        list.sort(function (a, b) {
            let c = primaryKey ? comparePersonByKey(primaryKey, a, b) : 0;
            if (!c && secondaryKey) c = comparePersonByKey(secondaryKey, a, b);
            if (!c) c = compareText(a.ksh, b.ksh);
            if (!c) c = compareText(a.name, b.name);
            return c;
        });
        return list;
    }

    /**
     * 座位号补零显示：开启时一位数补为两位数（1 → 01），三位及以上保持原样。
     */
    function formatSeatNo(value, pad) {
        const s = toText(value);
        if (!pad) return s;
        if (!/^\d+$/.test(s)) return s;
        return s.length < 2 ? '0' + s : s;
    }

    function displayType(typeId, typeName) {
        const id = toText(typeId);
        const name = toText(typeName);
        if (id && name && name !== id) return id + ' ' + name;
        return id || name;
    }

    const api = {
        DEFAULTS: DEFAULTS,
        PHOTO_CHECKLIST_LAYOUTS: PHOTO_CHECKLIST_LAYOUTS,
        PLAIN_CHECKLIST_PER_PAGE: PLAIN_CHECKLIST_PER_PAGE,
        PLAIN_CHECKLIST_DEFAULT: PLAIN_CHECKLIST_DEFAULT,
        DESK_LAYOUTS: DESK_LAYOUTS,
        DESK_LAYOUT_LIST: DESK_LAYOUT_LIST,
        TICKET_FORCE_SINGLE_SUBJECT_THRESHOLD: TICKET_FORCE_SINGLE_SUBJECT_THRESHOLD,
        MERGED_ROOM_MODES: MERGED_ROOM_MODES,
        MERGED_ROOM_MODE_OPTIONS: MERGED_ROOM_MODE_OPTIONS,
        STUDENT_HEADERS: STUDENT_HEADERS,
        ROOM_HEADERS: ROOM_HEADERS,
        NOTICE_HEADER: NOTICE_HEADER,
        SPLIT_MARKER: SPLIT_MARKER,
        toText: toText,
        isPlaceholder: isPlaceholder,
        cleanCell: cleanCell,
        normalizeIdCard: normalizeIdCard,
        deriveSex: deriveSex,
        makePersonKey: makePersonKey,
        parseNonNegativeInt: parseNonNegativeInt,
        colIndexToLetter: colIndexToLetter,
        colLetterToIndex: colLetterToIndex,
        compareText: compareText,
        compareClass: compareClass,
        sortPeople: sortPeople,
        formatSeatNo: formatSeatNo,
        displayType: displayType
    };
    return api;
});
