(function (root, factory) {
    const api = factory(root);
    if (typeof module === 'object' && module.exports) module.exports = api;
    root.Era2 = Object.assign(root.Era2 || {}, api);
})(typeof globalThis !== 'undefined' ? globalThis : this, function (root) {
    'use strict';

    function makeError(area, row, field, value, message) {
        return {level: 'error', area: area, row: row === undefined ? null : row, field: field || '', value: value === undefined ? '' : String(value), message: message};
    }

    function makeWarning(area, row, field, value, message) {
        return {level: 'warning', area: area, row: row === undefined ? null : row, field: field || '', value: value === undefined ? '' : String(value), message: message};
    }

    function emptyResult(parsed, ok, errors, warnings) {
        return {
            ok: !!ok,
            errors: errors || [],
            warnings: warnings || [],
            title: (parsed && parsed.title) || '',
            titleRaw: (parsed && parsed.titleRaw) || '',
            examNotice: (parsed && parsed.notice) || '',
            configs: [],
            allConfigs: [],
            registrations: [],
            people: [],
            schools: [],
            stats: {registrations: 0, persons: 0, configs: 0, activeConfigs: 0, schools: 0, mergeGroups: 0}
        };
    }

    function validateWorkbook(parsed) {
        if (!parsed) {
            return emptyResult({}, false, [makeError('结构', null, '文件', '', '没有可校验的数据')], []);
        }
        const errors = (parsed.structuralErrors || []).slice();
        const warnings = [];

        if (errors.some(function (e) {
            return e.level === 'error';
        })) {
            return emptyResult(parsed, false, errors, warnings);
        }

        const m = root.Era2;
        const rows = parsed.rows || [];

        // ---------- 1. 考场配置行 ----------
        const configs = [];
        rows.forEach(function (row) {
            if (!row.room) return;
            const raw = row.room;
            const rowNo = row.rowNumber;

            const typeId = m.toText(raw.typeId);
            if (!typeId) {
                errors.push(makeError('考场', rowNo, '类别代码', '', '类别代码为必填项'));
            }

            let capacity = null;
            const capParsed = m.parseNonNegativeInt(raw.capacity);
            if (capParsed.empty) {
                errors.push(makeError('考场', rowNo, '容纳人数', '', '容纳人数为必填项'));
            } else if (!capParsed.ok) {
                errors.push(makeError('考场', rowNo, '容纳人数', raw.capacity, '容纳人数必须为非负整数'));
            } else {
                capacity = capParsed.value;
            }

            let maxRooms = m.DEFAULTS.maxRooms;
            const maxParsed = m.parseNonNegativeInt(raw.maxRooms);
            if (maxParsed.empty) {
                maxRooms = m.DEFAULTS.maxRooms;
            } else if (!maxParsed.ok) {
                errors.push(makeError('考场', rowNo, '最大试场数', raw.maxRooms, '最大试场数必须为非负整数'));
                maxRooms = m.DEFAULTS.maxRooms;
            } else {
                maxRooms = maxParsed.value;
            }

            let roomNoLength = m.DEFAULTS.roomNoLength;
            const lenParsed = m.parseNonNegativeInt(raw.roomNoLength);
            if (lenParsed.empty) {
                roomNoLength = m.DEFAULTS.roomNoLength;
            } else if (!lenParsed.ok || lenParsed.value < 1 || lenParsed.value > 9) {
                errors.push(makeError('考场', rowNo, '试场号长度', raw.roomNoLength, '试场号长度必须为 1~9 的整数'));
                roomNoLength = m.DEFAULTS.roomNoLength;
            } else {
                roomNoLength = lenParsed.value;
            }

            configs.push({
                id: configs.length,
                sourceRow: rowNo,
                schoolId: raw.schoolId,
                schoolName: raw.schoolName,
                schoolAddress: raw.schoolAddress || '',
                typeId: typeId,
                typeName: raw.typeName || typeId,
                time: raw.time,
                maxRooms: maxRooms,
                roomNoLength: roomNoLength,
                capacity: capacity,
                mergeTag: raw.mergeTag,
                remark: raw.remark,
                registrations: []
            });
        });

        // ---------- 2. 考点解析 ----------
        const codes = new Set();
        configs.forEach(function (cfg) {
            if (cfg.schoolId) codes.add(cfg.schoolId);
        });
        const schoolMode = codes.size > 1 ? 'multi' : (codes.size === 1 ? 'single' : 'none');
        const singleCode = codes.size === 1 ? Array.from(codes)[0] : '';

        if (schoolMode === 'multi') {
            configs.forEach(function (cfg) {
                if (!cfg.schoolId) {
                    errors.push(makeError('考场', cfg.sourceRow, '考点代码', '', '考场区存在多个考点，该行必须填写考点代码'));
                }
            });
        } else if (schoolMode === 'single') {
            configs.forEach(function (cfg) {
                if (!cfg.schoolId) cfg.schoolId = singleCode;
            });
        }

        // 考点名称 / 考点地址统一
        const namesBySchool = new Map();
        const addressesBySchool = new Map();
        configs.forEach(function (cfg) {
            if (!namesBySchool.has(cfg.schoolId)) namesBySchool.set(cfg.schoolId, new Map());
            if (!addressesBySchool.has(cfg.schoolId)) addressesBySchool.set(cfg.schoolId, new Map());
            if (cfg.schoolName) {
                const map = namesBySchool.get(cfg.schoolId);
                if (!map.has(cfg.schoolName)) map.set(cfg.schoolName, cfg.sourceRow);
            }
            if (cfg.schoolAddress) {
                const map = addressesBySchool.get(cfg.schoolId);
                if (!map.has(cfg.schoolAddress)) map.set(cfg.schoolAddress, cfg.sourceRow);
            }
        });
        const canonicalSchoolName = {};
        namesBySchool.forEach(function (nameMap, sid) {
            const names = Array.from(nameMap.keys());
            if (names.length > 1) {
                warnings.push(makeWarning('考场', null, '考点名称', names.join(' / '),
                    '考点代码【' + (sid || '空') + '】存在多个考点名称，已使用“' + names[0] + '”'));
            }
            canonicalSchoolName[sid] = names.length ? names[0] : '';
        });
        const canonicalSchoolAddress = {};
        addressesBySchool.forEach(function (addrMap, sid) {
            const addresses = Array.from(addrMap.keys());
            if (addresses.length > 1) {
                warnings.push(makeWarning('考场', null, '考点地址', addresses.join(' / '),
                    '考点代码【' + (sid || '空') + '】存在多个考点地址，已使用“' + addresses[0] + '”'));
            }
            canonicalSchoolAddress[sid] = addresses.length ? addresses[0] : '';
        });
        configs.forEach(function (cfg) {
            const rawName = canonicalSchoolName[cfg.schoolId] || '';
            cfg.schoolNameRaw = rawName;
            cfg.schoolName = rawName || cfg.schoolId || '未命名考点';
            cfg.schoolAddress = canonicalSchoolAddress[cfg.schoolId] || '';
        });

        // 同一考点下类别代码唯一
        const seenConfig = new Map();
        configs.forEach(function (cfg) {
            if (!cfg.typeId) return;
            const key = cfg.schoolId + '\u0001' + cfg.typeId;
            if (seenConfig.has(key)) {
                const first = seenConfig.get(key);
                errors.push(makeError('考场', cfg.sourceRow, '类别代码', cfg.typeId,
                    '同一考点下类别代码【' + cfg.typeId + '】重复（与第 ' + first.sourceRow + ' 行冲突）'));
            } else {
                seenConfig.set(key, cfg);
            }
        });

        // ---------- 3. 考生行 ----------
        const regs = [];
        let regSeq = 0;
        const kshMap = new Map();      // ksh -> {name, row}
        const exactMap = new Map();    // personKey|typeId -> {row}
        const idMap = new Map();       // idCard -> {personKey, row, name, ksh}

        rows.forEach(function (row) {
            if (!row.student) return;
            const raw = row.student;
            const rowNo = row.rowNumber;

            const missing = [];
            if (!raw.name) missing.push('姓名');
            if (!raw.ksh) missing.push('准考证号');
            if (!raw.typeId) missing.push('类别代码');
            if (missing.length) {
                errors.push(makeError('考生', rowNo, missing.join('、'), '', '考生缺少必填项：' + missing.join('、')));
                return;
            }

            // 考点解析
            let sid = raw.schoolId;
            if (schoolMode === 'multi') {
                if (!sid) {
                    errors.push(makeError('考生', rowNo, '考点代码', '', '考场区存在多个考点，考生必须填写考点代码'));
                    return;
                }
                if (!codes.has(sid)) {
                    errors.push(makeError('考生', rowNo, '考点代码', sid, '考点代码【' + sid + '】未在考场区出现'));
                    return;
                }
            } else if (schoolMode === 'single') {
                if (sid && sid !== singleCode) {
                    errors.push(makeError('考生', rowNo, '考点代码', sid, '考点代码【' + sid + '】与考场区配置的考点代码【' + singleCode + '】不一致'));
                    return;
                }
                sid = singleCode;
            } else {
                if (sid) {
                    errors.push(makeError('考生', rowNo, '考点代码', sid, '考场区未设置考点代码，考生不应填写考点代码'));
                    return;
                }
                sid = '';
            }

            const idCard = m.normalizeIdCard(raw.idCard);
            const pKey = m.makePersonKey(raw.ksh, raw.name);

            // 同准考证号不同姓名
            if (kshMap.has(raw.ksh)) {
                const prev = kshMap.get(raw.ksh);
                if (prev.name !== raw.name) {
                    errors.push(makeError('考生', rowNo, '姓名', raw.name,
                        '准考证号【' + raw.ksh + '】对应了不同姓名（第 ' + prev.row + ' 行“' + prev.name + '”与第 ' + rowNo + ' 行“' + raw.name + '”）'));
                    return;
                }
            } else {
                kshMap.set(raw.ksh, {name: raw.name, row: rowNo});
            }

            // 同人同类别重复
            const exactKey = pKey + '\u0001' + raw.typeId;
            if (exactMap.has(exactKey)) {
                const prev = exactMap.get(exactKey);
                errors.push(makeError('考生', rowNo, '类别代码', raw.typeId,
                    '同一考生（' + raw.ksh + ' ' + raw.name + '）重复报考类别【' + raw.typeId + '】（与第 ' + prev.row + ' 行重复）'));
                return;
            }
            exactMap.set(exactKey, {row: rowNo});

            // 身份证号重复（不同人）
            if (idCard) {
                if (idMap.has(idCard)) {
                    const prev = idMap.get(idCard);
                    if (prev.personKey !== pKey) {
                        errors.push(makeError('考生', rowNo, '身份证号', idCard,
                            '身份证号【' + idCard + '】重复：第 ' + prev.row + ' 行“' + prev.name + '”与第 ' + rowNo + ' 行“' + raw.name + '”使用了同一身份证号'));
                    }
                } else {
                    idMap.set(idCard, {personKey: pKey, row: rowNo, name: raw.name, ksh: raw.ksh});
                }
            }

            regs.push({
                id: regSeq++,
                sourceRow: rowNo,
                name: raw.name,
                ksh: raw.ksh,
                idCard: idCard,
                className: raw.className,
                typeId: raw.typeId,
                schoolId: sid,
                personKey: pKey,
                configId: null
            });
        });

        // ---------- 4. 按人聚合与一致性 ----------
        const personMap = new Map();
        regs.forEach(function (reg) {
            let person = personMap.get(reg.personKey);
            if (!person) {
                person = {
                    personKey: reg.personKey,
                    ksh: reg.ksh,
                    name: reg.name,
                    idCard: '',
                    className: '',
                    sex: '未知',
                    registrations: []
                };
                personMap.set(reg.personKey, person);
            }
            person.registrations.push(reg);
        });

        personMap.forEach(function (person) {
            const classValues = new Map();
            const idValues = new Map();
            person.registrations.forEach(function (reg) {
                if (reg.className && !classValues.has(reg.className)) classValues.set(reg.className, reg.sourceRow);
                if (reg.idCard && !idValues.has(reg.idCard)) idValues.set(reg.idCard, reg.sourceRow);
            });
            if (classValues.size > 1) {
                const desc = Array.from(classValues.entries()).map(function (e) {
                    return '“' + e[0] + '”（第 ' + e[1] + ' 行）';
                }).join('、');
                errors.push(makeError('考生', person.registrations[0].sourceRow, '班级', Array.from(classValues.keys()).join(' / '),
                    '同一考生（' + person.ksh + ' ' + person.name + '）的班级不一致：' + desc));
            }
            if (idValues.size > 1) {
                const desc = Array.from(idValues.entries()).map(function (e) {
                    return '“' + e[0] + '”（第 ' + e[1] + ' 行）';
                }).join('、');
                errors.push(makeError('考生', person.registrations[0].sourceRow, '身份证号', Array.from(idValues.keys()).join(' / '),
                    '同一考生（' + person.ksh + ' ' + person.name + '）的身份证号不一致：' + desc));
            }
            person.className = classValues.size ? classValues.keys().next().value : '';
            person.idCard = idValues.size ? idValues.keys().next().value : '';
            person.sex = m.deriveSex(person.idCard);
        });

        // ---------- 5. 匹配考场配置 ----------
        const configByKey = new Map();
        configs.forEach(function (cfg) {
            if (!cfg.typeId) return;
            const key = cfg.schoolId + '\u0001' + cfg.typeId;
            if (!configByKey.has(key)) configByKey.set(key, cfg);
        });

        const unmatched = new Map();
        regs.forEach(function (reg) {
            const key = reg.schoolId + '\u0001' + reg.typeId;
            const cfg = configByKey.get(key);
            if (!cfg) {
                if (!unmatched.has(key)) {
                    unmatched.set(key, {schoolId: reg.schoolId, typeId: reg.typeId, regs: []});
                }
                unmatched.get(key).regs.push(reg);
            } else {
                reg.configId = cfg.id;
                cfg.registrations.push(reg);
            }
        });
        unmatched.forEach(function (u) {
            const rowList = u.regs.slice(0, 12).map(function (r) {
                return r.sourceRow;
            }).join('、');
            errors.push(makeError('考生', null, '类别代码', u.typeId,
                '考点【' + (canonicalSchoolName[u.schoolId] || u.schoolId || '未命名考点') + '】类别代码【' + u.typeId + '】未在考场区找到配置，共 ' +
                u.regs.length + ' 名考生（行号：' + rowList + (u.regs.length > 12 ? ' 等' : '') + '）'));
        });

        if (!configs.length) {
            errors.push(makeError('考场', null, '考场区', '', '未读取到考场配置数据'));
        }
        if (!regs.length) {
            errors.push(makeError('考生', null, '考生区', '', '未读取到有效的考生数据'));
        }

        // ---------- 6. 0 考生配置忽略与合并时间校验 ----------
        const activeConfigs = configs.filter(function (cfg) {
            return cfg.registrations.length > 0;
        });

        const mergeGroups = new Map();
        activeConfigs.forEach(function (cfg) {
            if (!cfg.mergeTag) return;
            const key = cfg.schoolId + '\u0001' + cfg.mergeTag;
            if (!mergeGroups.has(key)) mergeGroups.set(key, []);
            mergeGroups.get(key).push(cfg);
        });
        mergeGroups.forEach(function (group) {
            const timeMap = new Map();
            group.forEach(function (cfg) {
                const t = m.toText(cfg.time);
                if (!timeMap.has(t)) timeMap.set(t, []);
                timeMap.get(t).push(cfg);
            });
            if (timeMap.size > 1) {
                const desc = Array.from(timeMap.entries()).map(function (e) {
                    const t = e[0] || '（空）';
                    const rows = e[1].map(function (c) {
                        return '第' + c.sourceRow + '行[' + c.typeId + ']';
                    }).join('、');
                    return '时间“' + t + '”：' + rows;
                }).join('；');
                const first = group[0];
                errors.push(makeError('考场', null, '合并试场', first.mergeTag,
                    '合并标记【' + first.mergeTag + '】在考点【' + first.schoolName + '】下存在多个考试时间，不能合并。' + desc));
            }
        });

        // ---------- 7. 汇总 ----------
        const people = Array.from(personMap.values());
        const schoolSet = new Map();
        configs.forEach(function (cfg) {
            if (!schoolSet.has(cfg.schoolId)) {
                schoolSet.set(cfg.schoolId, {
                    schoolId: cfg.schoolId,
                    schoolName: canonicalSchoolName[cfg.schoolId] || cfg.schoolId || '未命名考点',
                    schoolNameRaw: canonicalSchoolName[cfg.schoolId] || '',
                    schoolAddress: canonicalSchoolAddress[cfg.schoolId] || ''
                });
            }
        });
        const matchedCount = regs.filter(function (r) {
            return r.configId !== null && r.configId !== undefined;
        }).length;

        const ok = !errors.some(function (e) {
            return e.level === 'error';
        });
        return {
            ok: ok,
            errors: errors,
            warnings: warnings,
            title: parsed.title || '',
            titleRaw: parsed.titleRaw || '',
            examNotice: parsed.notice || '',
            configs: activeConfigs,
            allConfigs: configs,
            registrations: regs,
            people: people,
            schools: Array.from(schoolSet.values()),
            stats: {
                registrations: matchedCount,
                totalRegistrations: regs.length,
                persons: people.length,
                configs: configs.length,
                activeConfigs: activeConfigs.length,
                ignoredConfigs: configs.length - activeConfigs.length,
                schools: schoolSet.size,
                mergeGroups: mergeGroups.size
            }
        };
    }

    return {
        validateWorkbook: validateWorkbook
    };
});
