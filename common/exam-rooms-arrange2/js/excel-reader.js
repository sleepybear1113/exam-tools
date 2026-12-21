(function (root, factory) {
    const api = factory(root);
    if (typeof module === 'object' && module.exports) module.exports = api;
    root.Era2 = Object.assign(root.Era2 || {}, api);
})(typeof globalThis !== 'undefined' ? globalThis : this, function (root) {
    'use strict';

    function getXLSX() {
        if (root.XLSX) return root.XLSX;
        if (typeof require === 'function') {
            try {
                return require('../../../lib/sheetjs/0.20.3/xlsx.full.min.js');
            } catch (e) {
                return null;
            }
        }
        return null;
    }

    function M() {
        return root.Era2 || {};
    }

    function parseExamTitle(raw) {
        const s = M().toText(raw);
        const start = s.indexOf('【');
        const end = s.lastIndexOf('】');
        if (start < 0 || end < 0 || end <= start) {
            return {title: '', error: '标题格式不正确：第 1 行标题需包含【】包裹的考试名称'};
        }
        const inner = s.slice(start + 1, end).trim();
        if (!inner) {
            return {title: '', error: '标题格式不正确：【】内的考试名称为空'};
        }
        return {title: inner, error: null};
    }

    function structuralError(field, message, row) {
        return {
            level: 'error',
            area: '结构',
            row: row === undefined ? null : row,
            field: field || '',
            value: '',
            message: message
        };
    }

    function readWorkbook(arrayBuffer) {
        const XLSX = getXLSX();
        const m = M();
        const errors = [];
        const emptyResult = {
            sheetName: '',
            titleRaw: '',
            title: '',
            headerRowNumber: 0,
            headers: [],
            splitColIndex: -1,
            studentCols: {},
            roomCols: {},
            noticeCol: -1,
            notice: '',
            rows: [],
            hasExportColumns: false,
            structuralErrors: errors
        };

        if (!XLSX) {
            errors.push(structuralError('运行环境', '未加载 SheetJS 库，无法读取 Excel 文件'));
            return emptyResult;
        }

        let workbook;
        try {
            workbook = XLSX.read(new Uint8Array(arrayBuffer), {type: 'array', cellDates: false});
        } catch (e) {
            errors.push(structuralError('文件', '无法解析 Excel 文件（请确认是 .xlsx 文件且未加密）：' + (e && e.message ? e.message : e)));
            return emptyResult;
        }

        if (!workbook.SheetNames || workbook.SheetNames.length === 0) {
            errors.push(structuralError('文件', 'Excel 文件中没有工作表'));
            return emptyResult;
        }

        const sheetName = workbook.SheetNames[0];
        const ws = workbook.Sheets[sheetName];
        if (!ws) {
            errors.push(structuralError('文件', '无法读取第一个工作表'));
            return emptyResult;
        }

        let aoa;
        try {
            aoa = XLSX.utils.sheet_to_json(ws, {
                header: 1,
                raw: false,
                defval: '',
                blankrows: true
            });
        } catch (e) {
            errors.push(structuralError('文件', '工作簿内容读取失败：' + (e && e.message ? e.message : e)));
            return emptyResult;
        }

        // 标题：第 1 行第一个单元格
        const titleRaw = m.toText((aoa[0] && aoa[0][0]) || '');
        const titleParsed = parseExamTitle(titleRaw);
        if (titleParsed.error) errors.push(structuralError('标题', titleParsed.error, 1));

        // 表头行：查找 !分割列!
        let headerIdx = -1;
        let splitColIndex = -1;
        const scanLimit = Math.min(aoa.length, 30);
        for (let r = 0; r < scanLimit && headerIdx < 0; r++) {
            const row = aoa[r] || [];
            for (let c = 0; c < row.length; c++) {
                if (m.toText(row[c]) === m.SPLIT_MARKER) {
                    headerIdx = r;
                    splitColIndex = c;
                    break;
                }
            }
        }
        if (headerIdx < 0) {
            errors.push(structuralError('分割列', '未找到“!分割列!”标记，无法区分考生区与考场区'));
            return Object.assign({}, emptyResult, {sheetName, titleRaw});
        }

        const headerRow = (aoa[headerIdx] || []).map(function (c) {
            return m.toText(c);
        });
        const headerRowNumber = headerIdx + 1;

        const studentHeaders = m.STUDENT_HEADERS;
        const roomHeaders = m.ROOM_HEADERS;
        const studentCols = {};
        const roomCols = {};
        Object.keys(studentHeaders).forEach(function (k) {
            studentCols[k] = -1;
        });
        Object.keys(roomHeaders).forEach(function (k) {
            roomCols[k] = -1;
        });

        const studentNameToKey = {};
        Object.keys(studentHeaders).forEach(function (k) {
            studentNameToKey[studentHeaders[k]] = k;
        });
        const roomNameToKey = {};
        Object.keys(roomHeaders).forEach(function (k) {
            roomNameToKey[roomHeaders[k]] = k;
        });

        // 左侧：考生区
        for (let c = 0; c < splitColIndex; c++) {
            const name = headerRow[c] || '';
            if (!name) continue;
            const key = studentNameToKey[name];
            if (!key) continue;
            if (studentCols[key] >= 0) {
                errors.push(structuralError(name, '考生区表头“' + name + '”重复出现，无法确定使用哪一列', headerRowNumber));
            } else {
                studentCols[key] = c;
            }
        }

        // 右侧：考场区 + 必读区
        let noticeCol = -1;
        for (let c = splitColIndex + 1; c < headerRow.length; c++) {
            const name = headerRow[c] || '';
            if (!name) continue;
            if (name === m.NOTICE_HEADER) {
                if (noticeCol >= 0) {
                    errors.push(structuralError(name, '考场区表头“' + name + '”重复出现', headerRowNumber));
                } else {
                    noticeCol = c;
                }
                continue;
            }
            const key = roomNameToKey[name];
            if (!key) continue;
            if (roomCols[key] >= 0) {
                errors.push(structuralError(name, '考场区表头“' + name + '”重复出现，无法确定使用哪一列', headerRowNumber));
            } else {
                roomCols[key] = c;
            }
        }

        // 必需表头
        const requiredStudent = [
            ['name', '姓名'],
            ['ksh', '准考证号'],
            ['typeId', '类别代码']
        ];
        requiredStudent.forEach(function (item) {
            if (studentCols[item[0]] < 0) {
                errors.push(structuralError(item[1], '考生区缺少必需表头“' + item[1] + '”', headerRowNumber));
            }
        });
        const requiredRoom = [
            ['typeId', '类别代码'],
            ['capacity', '容纳人数']
        ];
        requiredRoom.forEach(function (item) {
            if (roomCols[item[0]] < 0) {
                errors.push(structuralError(item[1], '考场区缺少必需表头“' + item[1] + '”', headerRowNumber));
            }
        });

        // 区分割/必需表头有问题时仍继续读取可读部分，最终由 validator 阻断
        function cellAt(row, col) {
            if (col < 0 || col === undefined) return '';
            return m.cleanCell(row[col]);
        }

        const rows = [];
        for (let r = headerIdx + 1; r < aoa.length; r++) {
            const row = aoa[r] || [];
            const rowNumber = r + 1;

            const st = {
                name: cellAt(row, studentCols.name),
                ksh: cellAt(row, studentCols.ksh),
                idCard: cellAt(row, studentCols.idCard),
                className: cellAt(row, studentCols.className),
                typeId: cellAt(row, studentCols.typeId),
                schoolId: cellAt(row, studentCols.schoolId),
                roomNo: cellAt(row, studentCols.roomNo),
                seatNo: cellAt(row, studentCols.seatNo)
            };
            // 试场号/座位号导入时忽略，不作为“有内容”的判断依据
            const stHasAny = !!(st.name || st.ksh || st.idCard || st.className || st.typeId || st.schoolId);

            const rm = {
                schoolId: cellAt(row, roomCols.schoolId),
                schoolName: cellAt(row, roomCols.schoolName),
                schoolAddress: cellAt(row, roomCols.schoolAddress),
                typeId: cellAt(row, roomCols.typeId),
                typeName: cellAt(row, roomCols.typeName),
                time: cellAt(row, roomCols.time),
                maxRooms: cellAt(row, roomCols.maxRooms),
                roomNoLength: cellAt(row, roomCols.roomNoLength),
                capacity: cellAt(row, roomCols.capacity),
                mergeTag: cellAt(row, roomCols.mergeTag),
                remark: cellAt(row, roomCols.remark)
            };
            const rmHasAny = Object.keys(rm).some(function (k) {
                return !!rm[k];
            });

            if (!stHasAny && !rmHasAny) continue;

            rows.push({
                rowNumber: rowNumber,
                student: stHasAny ? st : null,
                room: rmHasAny ? rm : null
            });
        }

        // 必读：表头下该列第一个非空单元格（合并单元格取左上角）
        let notice = '';
        if (noticeCol >= 0) {
            for (let r = headerIdx + 1; r < aoa.length; r++) {
                const row = aoa[r] || [];
                const val = m.cleanCell(row[noticeCol]);
                if (val) {
                    notice = val;
                    break;
                }
            }
        }

        return {
            sheetName: sheetName,
            titleRaw: titleRaw,
            title: titleParsed.title,
            headerRowNumber: headerRowNumber,
            headers: headerRow,
            splitColIndex: splitColIndex,
            studentCols: studentCols,
            roomCols: roomCols,
            noticeCol: noticeCol,
            notice: notice,
            rows: rows,
            hasExportColumns: studentCols.roomNo >= 0 && studentCols.seatNo >= 0,
            structuralErrors: errors
        };
    }

    return {
        readWorkbook: readWorkbook,
        parseExamTitle: parseExamTitle
    };
});
