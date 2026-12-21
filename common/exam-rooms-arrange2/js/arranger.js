(function (root, factory) {
    const api = factory(root);
    if (typeof module === 'object' && module.exports) module.exports = api;
    root.Era2 = Object.assign(root.Era2 || {}, api);
})(typeof globalThis !== 'undefined' ? globalThis : this, function (root) {
    'use strict';

    function fisherYates(list, rng) {
        const arr = list.slice();
        const rand = typeof rng === 'function' ? rng : Math.random;
        for (let i = arr.length - 1; i > 0; i--) {
            const j = Math.floor(rand() * (i + 1));
            const tmp = arr[i];
            arr[i] = arr[j];
            arr[j] = tmp;
        }
        return arr;
    }

    function orderValue(state) {
        return typeof state.cfg.sourceRow === 'number' ? state.cfg.sourceRow : state.order;
    }

    function displayType(cfg, m) {
        return m && m.displayType ? m.displayType(cfg.typeId, cfg.typeName) : (cfg.typeId || cfg.typeName || '');
    }

    /**
     * 编排。
     * @param {{configs:Array, random?:boolean, rng?:Function}} options
     * configs 需为校验后的有效配置行（含 registrations），0 考生配置可传入但会被忽略。
     */
    function arrange(options) {
        const m = root.Era2 || {};
        const configs = (options && options.configs) || [];
        const random = !!(options && options.random);
        const rng = options && options.rng;
        const errors = [];

        const active = configs.filter(function (cfg) {
            return (cfg.registrations || []).length > 0;
        });
        if (!active.length) {
            errors.push({level: 'error', area: '编排', row: null, field: '考生', value: '', message: '没有可编排的考生数据'});
            return {ok: false, errors: errors, rooms: [], registrations: [], stats: null};
        }

        // ---------- 1. 每个配置行自身排法 ----------
        // 模型：每个标记行拆分为「已坐满的自有试场」+「尾数试场（宿主槽位）」；
        // 标记组内所有尾数学生（含超出 N*C 的溢出学生）统一按 Excel 行序依次装入组内已有尾数试场；
        // 装不满的尾数试场（宿主槽位）会被消除，从而实现尾数试场合并；不允许启用未使用的空试场。
        const states = [];
        active.forEach(function (cfg, index) {
            const rawPool = (cfg.registrations || []).slice();
            const pool = random ? fisherYates(rawPool, rng) : rawPool;
            const count = pool.length;
            const N = cfg.maxRooms;
            const C = cfg.capacity;
            const state = {
                cfg: cfg,
                order: index,
                orderValue: typeof cfg.sourceRow === 'number' ? cfg.sourceRow : index,
                pool: pool,
                count: count,
                rooms: [],
                mergeableRegs: [],
                hostSlots: [],
                isMarked: !!m.toText(cfg.mergeTag)
            };

            if (!Number.isFinite(N) || N < 0 || !Number.isFinite(C) || C < 0) {
                errors.push({
                    level: 'error', area: '编排', row: cfg.sourceRow, field: '类别代码', value: cfg.typeId,
                    message: '类别【' + displayType(cfg, m) + '】的最大试场数或容纳人数无效，无法安排'
                });
                states.push(state);
                return;
            }

            function addRoom(roomIndex, occupants) {
                const room = {
                    tempKey: 'r:' + cfg.id + ':' + roomIndex,
                    ownerState: state,
                    ownerConfigId: cfg.id,
                    roomIndex: roomIndex,
                    capacity: C,
                    occupants: occupants || [],
                    roomNo: ''
                };
                state.rooms.push(room);
                return room;
            }

            function fillFullRooms(roomCount, sourceRegs) {
                for (let r = 1; r <= roomCount; r++) {
                    const occupants = [];
                    for (let i = (r - 1) * C; i < r * C && i < sourceRegs.length; i++) {
                        occupants.push({reg: sourceRegs[i], fromState: state});
                    }
                    addRoom(r, occupants);
                }
            }

            if (!state.isMarked) {
                if (N <= 0 || C <= 0) {
                    errors.push({
                        level: 'error', area: '编排', row: cfg.sourceRow, field: '类别代码', value: cfg.typeId,
                        message: '类别【' + displayType(cfg, m) + '】未标记合并试场，最大试场数和容纳人数必须大于 0'
                    });
                    states.push(state);
                    return;
                }
                const cap = N * C;
                if (count > cap) {
                    errors.push({
                        level: 'error', area: '编排', row: cfg.sourceRow, field: '类别代码', value: cfg.typeId,
                        message: '类别【' + displayType(cfg, m) + '】考生 ' + count + ' 人，最大试场数×容纳人数 = ' +
                            N + '×' + C + ' = ' + cap + ' 人，容量不足（缺 ' + (count - cap) + ' 人）'
                    });
                }
                const k = C > 0 ? Math.ceil(count / C) : 0;
                fillFullRooms(k, pool);
            } else {
                if (N <= 0 || C <= 0) {
                    // 允许为 0：全部考生待合并，无自有试场、无尾数试场容量
                    state.mergeableRegs = pool.slice();
                } else if (count > N * C) {
                    // 前 N 个试场全部坐满，其余考生并入组内其他尾数试场
                    const ownCount = N * C;
                    fillFullRooms(N, pool.slice(0, ownCount));
                    state.mergeableRegs = pool.slice(ownCount);
                } else {
                    const k = Math.ceil(count / C); // >= 1
                    const tailCount = count - (k - 1) * C; // 1..C
                    if (tailCount === C) {
                        // 恰好坐满：最后一场为满场，无尾数可合并
                        fillFullRooms(k, pool);
                    } else {
                        // 前 k-1 个试场坐满；最后一个未坐满的试场作为「尾数试场」候选宿主槽位
                        if (k - 1 > 0) fillFullRooms(k - 1, pool.slice(0, (k - 1) * C));
                        state.mergeableRegs = pool.slice((k - 1) * C);
                        state.hostSlots.push({
                            state: state,
                            roomIndex: k,
                            capacity: C,
                            remaining: C,
                            entries: []
                        });
                    }
                }
            }
            states.push(state);
        });

        // 行序（Excel 行序）
        const orderedStates = states.slice().sort(function (a, b) {
            return (a.orderValue - b.orderValue) || (a.order - b.order);
        });

        // ---------- 2. 合并组校验与尾数试场合并 ----------
        const markedGroups = new Map();
        orderedStates.forEach(function (st) {
            if (!st.isMarked) return;
            const key = st.cfg.schoolId + '\u0001' + m.toText(st.cfg.mergeTag);
            if (!markedGroups.has(key)) markedGroups.set(key, []);
            markedGroups.get(key).push(st);
        });

        const mergeGroupKeys = [];
        markedGroups.forEach(function (group, key) {
            const cfg0 = group[0].cfg;
            // 时间一致性
            const timeSet = new Set();
            group.forEach(function (st) {
                timeSet.add(m.toText(st.cfg.time));
            });
            if (timeSet.size > 1) {
                errors.push({
                    level: 'error', area: '编排', row: null, field: '合并试场', value: cfg0.mergeTag,
                    message: '合并标记【' + cfg0.mergeTag + '】在考点【' + cfg0.schoolName + '】下的考试时间不一致，不能合并'
                });
                return;
            }

            const mergeTotal = group.reduce(function (sum, st) {
                return sum + st.mergeableRegs.length;
            }, 0);
            const hostCapacityTotal = group.reduce(function (sum, st) {
                return sum + st.hostSlots.reduce(function (s2, slot) {
                    return s2 + slot.capacity;
                }, 0);
            }, 0);

            if (mergeTotal > hostCapacityTotal) {
                const details = group.map(function (st) {
                    const c = st.cfg;
                    const slotCapacity = st.hostSlots.length ? st.hostSlots[0].capacity : 0;
                    return '第' + c.sourceRow + '行 类别【' + displayType(c, m) + '】：考生 ' + st.count + ' 人，最大试场数 ' +
                        c.maxRooms + '，容纳人数 ' + c.capacity + '，已坐满自有试场 ' + st.rooms.length + ' 个，待合并尾数/溢出 ' +
                        st.mergeableRegs.length + ' 人，尾数试场容量 ' + slotCapacity + ' 人';
                });
                errors.push({
                    level: 'error', area: '编排', row: null, field: '合并试场', value: cfg0.mergeTag,
                    message: '合并标记【' + cfg0.mergeTag + '】在考点【' + cfg0.schoolName + '】时间【' + (m.toText(cfg0.time) || '（空）') +
                        '】下放不下：待合并考生 ' + mergeTotal + ' 人，所有尾数试场总容量 ' + hostCapacityTotal + ' 人，缺额 ' +
                        (mergeTotal - hostCapacityTotal) + ' 人（不允许启用未使用的空试场）',
                    details: details
                });
                return;
            }

            mergeGroupKeys.push(key);

            const hosts = [];
            group.forEach(function (st) {
                st.hostSlots.forEach(function (slot) {
                    hosts.push(slot);
                });
            });

            // 组内待合并学生按 Excel 行序、行内编排顺序，依次填入首个有剩余容量的尾数试场，填满后顺延
            group.forEach(function (st) {
                st.mergeableRegs.forEach(function (reg) {
                    let placed = false;
                    for (let i = 0; i < hosts.length; i++) {
                        const h = hosts[i];
                        if (h.remaining <= 0) continue;
                        h.entries.push({reg: reg, fromState: st});
                        h.remaining--;
                        placed = true;
                        break;
                    }
                    if (!placed) {
                        errors.push({
                            level: 'error', area: '编排', row: cfg0.sourceRow, field: '合并试场', value: cfg0.mergeTag,
                            message: '合并标记【' + cfg0.mergeTag + '】的尾数试场容量不足，无法安置待合并考生'
                        });
                    }
                });
            });

            // 有学生的尾数试场保留为物理试场；没有学生的尾数试场槽位被消除（即尾数试场合并）
            group.forEach(function (st) {
                st.hostSlots.forEach(function (slot) {
                    if (!slot.entries.length) return;
                    const room = addHostRoom(st, slot);
                    st.rooms.push(room);
                });
            });
        });

        function addHostRoom(st, slot) {
            return {
                tempKey: 'r:' + st.cfg.id + ':' + slot.roomIndex,
                ownerState: st,
                ownerConfigId: st.cfg.id,
                roomIndex: slot.roomIndex,
                capacity: slot.capacity,
                occupants: slot.entries,
                roomNo: ''
            };
        }

        if (errors.length) {
            return {ok: false, errors: errors, rooms: [], registrations: [], stats: null};
        }

        // ---------- 3. 试场号编号：按（考点 + 考试时间）全局连续 ----------
        const timeGroups = new Map();
        orderedStates.forEach(function (st) {
            const key = st.cfg.schoolId + '\u0001' + m.toText(st.cfg.time);
            if (!timeGroups.has(key)) timeGroups.set(key, []);
            timeGroups.get(key).push(st);
        });
        timeGroups.forEach(function (groupStates) {
            const rooms = [];
            let maxLen = 0;
            groupStates.forEach(function (st) {
                const len = Number(st.cfg.roomNoLength) || (m.DEFAULTS ? m.DEFAULTS.roomNoLength : 3);
                if (len > maxLen) maxLen = len;
            });
            if (!maxLen) maxLen = m.DEFAULTS ? m.DEFAULTS.roomNoLength : 3;
            groupStates.forEach(function (st) {
                st.rooms.forEach(function (r) {
                    rooms.push(r);
                });
            });
            rooms.forEach(function (r, i) {
                r.roomNo = String(i + 1).padStart(maxLen, '0');
            });
        });

        // ---------- 4. 生成物理试场、座位块与座位号 ----------
        const configOrder = new Map();
        orderedStates.forEach(function (st) {
            configOrder.set(st.cfg.id, st.orderValue);
        });

        const decoratedMap = new Map();
        const roomsOut = [];

        orderedStates.forEach(function (st) {
            st.rooms.sort(function (a, b) {
                return a.roomIndex - b.roomIndex;
            });
            st.rooms.forEach(function (r) {
                const blockMap = new Map();

                function addToBlock(cfg, reg) {
                    if (!blockMap.has(cfg.id)) {
                        blockMap.set(cfg.id, {
                            configId: cfg.id,
                            typeId: cfg.typeId,
                            typeName: cfg.typeName,
                            order: configOrder.has(cfg.id) ? configOrder.get(cfg.id) : 0,
                            cfg: cfg,
                            rawRegs: []
                        });
                    }
                    blockMap.get(cfg.id).rawRegs.push(reg);
                }

                r.occupants.forEach(function (entry) {
                    addToBlock(entry.fromState.cfg, entry.reg);
                });

                let blocks = Array.from(blockMap.values());
                // 按块人数升序，人数相同按配置行 Excel 行序
                blocks.forEach(function (b) {
                    b.count = b.rawRegs.length;
                });
                blocks.sort(function (a, b) {
                    return (a.count - b.count) || (a.order - b.order);
                });

                let seatNo = 1;
                const students = [];
                blocks.forEach(function (b) {
                    b.regs = [];
                    b.rawRegs.forEach(function (rawReg) {
                        const dec = Object.assign({}, rawReg, {
                            typeName: b.cfg.typeName,
                            time: b.cfg.time,
                            remark: b.cfg.remark,
                            schoolName: b.cfg.schoolName,
                            schoolNameRaw: (b.cfg.schoolNameRaw !== undefined ? b.cfg.schoolNameRaw : b.cfg.schoolName),
                            schoolAddress: b.cfg.schoolAddress || '',
                            typeId: b.cfg.typeId,
                            schoolId: b.cfg.schoolId,
                            roomKey: r.tempKey,
                            roomNo: r.roomNo,
                            seatNo: seatNo++,
                            isMergedIn: b.cfg.id !== st.cfg.id,
                            roomOwnerConfigId: st.cfg.id,
                            roomOwnerTypeId: st.cfg.typeId
                        });
                        decoratedMap.set(dec.id, dec);
                        b.regs.push(dec);
                        students.push(dec);
                    });
                    delete b.rawRegs;
                    delete b.cfg;
                });

                const catMap = new Map();
                blocks.forEach(function (b) {
                    if (!catMap.has(b.configId)) {
                        catMap.set(b.configId, {
                            configId: b.configId,
                            typeId: b.typeId,
                            typeName: b.typeName,
                            order: b.order
                        });
                    }
                });
                const categoryList = Array.from(catMap.values()).sort(function (a, b) {
                    return a.order - b.order;
                }).map(function (c) {
                    return {configId: c.configId, typeId: c.typeId, typeName: c.typeName};
                });

                const roomOut = {
                    key: r.tempKey,
                    schoolId: st.cfg.schoolId,
                    schoolName: st.cfg.schoolName,
                    time: st.cfg.time,
                    ownerConfigId: st.cfg.id,
                    ownerTypeId: st.cfg.typeId,
                    ownerTypeName: st.cfg.typeName,
                    roomIndexInOwner: r.roomIndex,
                    roomNo: r.roomNo,
                    capacity: r.capacity,
                    isMerged: blocks.length > 1,
                    blocks: blocks.map(function (b) {
                        return {
                            configId: b.configId,
                            typeId: b.typeId,
                            typeName: b.typeName,
                            count: b.count,
                            studentIds: b.regs.map(function (s) {
                                return s.id;
                            }),
                            students: b.regs
                        };
                    }),
                    categoryList: categoryList,
                    students: students
                };
                roomsOut.push(roomOut);
            });
        });

        const registrations = Array.from(decoratedMap.values()).sort(function (a, b) {
            return a.id - b.id;
        });

        let mergedRoomCount = 0;
        let spillRegCount = 0;
        roomsOut.forEach(function (room) {
            if (room.isMerged) mergedRoomCount++;
            room.students.forEach(function (s) {
                if (s.isMergedIn) spillRegCount++;
            });
        });

        return {
            ok: true,
            errors: [],
            rooms: roomsOut,
            registrations: registrations,
            stats: {
                totalRooms: roomsOut.length,
                mergedRoomCount: mergedRoomCount,
                spillRegistrations: spillRegCount,
                mergeGroupCount: mergeGroupKeys.length
            }
        };
    }

    return {
        arrange: arrange,
        fisherYates: fisherYates
    };
});
