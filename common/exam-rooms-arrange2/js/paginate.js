(function (root, factory) {
    const api = factory(root);
    if (typeof module === 'object' && module.exports) module.exports = api;
    root.Era2 = Object.assign(root.Era2 || {}, api);
})(typeof globalThis !== 'undefined' ? globalThis : this, function (root) {
    'use strict';

    /**
     * 按物理试场分页，每个试场独立从第 1 页开始。
     * @returns {Array} pages: {key, room, students, pageIndex, totalPages, startIndex, endIndex}
     */
    function paginateRooms(rooms, perPage) {
        const pages = [];
        const pp = Math.max(1, Number(perPage) || 1);
        (rooms || []).forEach(function (room) {
            const students = room.students || [];
            if (!students.length) return;
            const totalPages = Math.ceil(students.length / pp);
            for (let p = 0; p < totalPages; p++) {
                const start = p * pp;
                const chunk = students.slice(start, start + pp);
                pages.push({
                    key: room.key + '::' + p,
                    room: room,
                    students: chunk,
                    pageIndex: p,
                    totalPages: totalPages,
                    startIndex: start,
                    endIndex: start + chunk.length
                });
            }
        });
        return pages;
    }

    /**
     * 准考证分页。
     * @param {Array} people 已排序的人员（含 registrations）
     * @param {number} perPage 1 或 2
     * @param {number} threshold 强制单人页的科目数阈值（超过即强制单人页）
     */
    function buildTicketPages(people, perPage, threshold) {
        const list = people || [];
        const limit = threshold === undefined ? 4 : threshold;
        const mode = Number(perPage) === 2 ? 2 : 1;
        const pages = [];
        if (mode === 1) {
            list.forEach(function (person, idx) {
                pages.push({
                    key: 'ticket-1-' + (person.personKey || idx),
                    kind: 'single',
                    people: [person],
                    forced: false
                });
            });
            return pages;
        }

        let pending = null;
        function flushPending() {
            if (!pending) return;
            pages.push({
                key: 'ticket-pair-' + (pending.personKey || pages.length),
                kind: 'pair',
                people: [pending, null],
                forced: false
            });
            pending = null;
        }

        list.forEach(function (person, idx) {
            const subjectCount = (person.registrations || []).length;
            if (subjectCount > limit) {
                flushPending();
                pages.push({
                    key: 'ticket-forced-' + (person.personKey || idx),
                    kind: 'single',
                    people: [person],
                    forced: true
                });
                return;
            }
            if (!pending) {
                pending = person;
            } else {
                pages.push({
                    key: 'ticket-pair-' + (pending.personKey || pages.length) + '-' + (person.personKey || idx),
                    kind: 'pair',
                    people: [pending, person],
                    forced: false
                });
                pending = null;
            }
        });
        flushPending();
        return pages;
    }

    function getForcedSinglePeople(people, perPage, threshold) {
        if (Number(perPage) !== 2) return [];
        const limit = threshold === undefined ? 4 : threshold;
        return (people || []).filter(function (p) {
            return (p.registrations || []).length > limit;
        });
    }

    /**
     * 按类别拆分合并试场：每个类别块生成一个独立的打印用“试场”对象。
     * 顺序沿用考场内座位块顺序（人数少的类别在前、并列按配置行序）。
     * 单类别试场原样返回；不改动学生的座位号。
     */
    function splitRoomsByCategory(rooms) {
        const out = [];
        (rooms || []).forEach(function (room) {
            const blocks = room.blocks || [];
            if (blocks.length <= 1) {
                out.push(room);
                return;
            }
            blocks.forEach(function (block) {
                const students = (block.students || []).slice();
                const cat = (room.categoryList || []).find(function (c) {
                    return c.configId === block.configId;
                }) || {configId: block.configId, typeId: block.typeId, typeName: block.typeName};
                out.push(Object.assign({}, room, {
                    key: room.key + '::cat-' + block.configId,
                    capacity: students.length,
                    isMerged: false,
                    splitFromMerged: true,
                    blocks: [Object.assign({}, block, {students: students})],
                    categoryList: [Object.assign({}, cat)],
                    students: students
                }));
            });
        });
        return out;
    }

    /**
     * “拆分打印·座位号从 1 重排”：合并试场内每个类别块分别从 1 开始重新编号座位。
     * 返回新的试场数组与新的报名记录（座位号同步更新），供准考证/导出/打印统一使用。
     */
    function renumberRoomsByCategory(rooms, registrations) {
        const seatById = new Map();
        const newRooms = (rooms || []).map(function (room) {
            const blocks = room.blocks || [];
            if (!blocks.length || blocks.length <= 1) {
                // 单类别试场原本即从 1 连续编号，保持不变
                return room;
            }
            let allStudents = [];
            const newBlocks = blocks.map(function (block) {
                const students = (block.students || []).map(function (s, i) {
                    const seatNo = i + 1;
                    seatById.set(s.id, seatNo);
                    return Object.assign({}, s, {seatNo: seatNo});
                });
                allStudents = allStudents.concat(students);
                return Object.assign({}, block, {
                    students: students,
                    studentIds: students.map(function (s) {
                        return s.id;
                    })
                });
            });
            return Object.assign({}, room, {
                blocks: newBlocks,
                students: allStudents
            });
        });
        const newRegs = (registrations || []).map(function (r) {
            if (!seatById.has(r.id)) return r;
            return Object.assign({}, r, {seatNo: seatById.get(r.id)});
        });
        return {rooms: newRooms, registrations: newRegs};
    }

    /**
     * 根据合并试场打印方式返回用于核对单/桌贴的试场视图。
     */
    function buildPrintRooms(rooms, mode) {
        if (!mode || mode === 'merged') return (rooms || []).slice();
        return splitRoomsByCategory(rooms);
    }

    return {
        paginateRooms: paginateRooms,
        buildTicketPages: buildTicketPages,
        getForcedSinglePeople: getForcedSinglePeople,
        splitRoomsByCategory: splitRoomsByCategory,
        renumberRoomsByCategory: renumberRoomsByCategory,
        buildPrintRooms: buildPrintRooms
    };
});
