const test = require('node:test');
const assert = require('node:assert/strict');
const path = require('node:path');
const fs = require('node:fs');
const XLSX = require('../../../lib/sheetjs/0.20.3/xlsx.full.min.js');

require('../js/models.js');
require('../js/excel-reader.js');
require('../js/validator.js');
require('../js/arranger.js');
require('../js/paginate.js');
require('../js/photo-matcher.js');
require('../js/excel-export.js');

const E = globalThis.Era2;

function buildXlsx(options) {
    const opts = options || {};
    const title = opts.title !== undefined ? opts.title : '考试名称：【2026年测试考试】（请修改）';
    const header = opts.header || [
        '姓名', '准考证号', '身份证号', '班级', '类别代码', '考点代码', '试场号', '座位号', '',
        '!分割列!', '',
        '考点代码', '考点名称', '考点地址', '类别代码', '类别名称', '考试时间', '最大试场数', '试场号长度', '容纳人数', '合并试场', '备注', '',
        '准考证考生必读'
    ];
    const students = opts.students || [];
    const rooms = opts.rooms || [];
    const notice = opts.notice !== undefined ? opts.notice : '考生必读内容';
    const dataLen = Math.max(students.length, rooms.length);
    const rows = [[title], header];
    for (let i = 0; i < dataLen; i++) {
        const s = students[i] || {};
        const r = rooms[i] || {};
        rows.push([
            s.name || '', s.ksh || '', s.idCard || '', s.className || '', s.typeId || '', s.schoolId || '', '', '',
            '',
            i === 0 ? '请勿删除' : '', '',
            r.schoolId || '', r.schoolName || '', r.schoolAddress || '', r.typeId || '', r.typeName || '', r.time || '',
            r.maxRooms === undefined ? '' : String(r.maxRooms),
            r.roomNoLength === undefined ? '' : String(r.roomNoLength),
            r.capacity === undefined ? '' : String(r.capacity),
            r.mergeTag || '', r.remark || '', '',
            i === 0 ? notice : ''
        ]);
    }
    const ws = XLSX.utils.aoa_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, '模板');
    return XLSX.write(wb, {type: 'array', bookType: 'xlsx'});
}

function readAndValidate(options) {
    const buf = buildXlsx(options);
    const parsed = E.readWorkbook(buf);
    const result = E.validateWorkbook(parsed);
    return {parsed, result, buf};
}

function makeStudents(typeId, count, opts) {
    const o = opts || {};
    const start = o.start || 0;
    const list = [];
    for (let i = 0; i < count; i++) {
        const n = start + i;
        list.push({
            name: (o.namePrefix || '考生') + n,
            ksh: String(25000000000000 + (o.kshOffset || 0) + n),
            idCard: o.noId ? '' : '33010120000101' + String(1000 + (o.kshOffset || 0) + n).slice(-4),
            className: o.className !== undefined ? o.className : String((n % 3) + 1),
            typeId: typeId,
            schoolId: o.schoolId || ''
        });
    }
    return list;
}

test('标题解析：保留内部【】；无括号或空内容报错', () => {
    const p1 = E.parseExamTitle('考试名称：【2026年【模拟】考试】（请修改括号内的）');
    assert.equal(p1.title, '2026年【模拟】考试');
    const p2 = E.parseExamTitle('2026年考试（请修改）');
    assert.ok(p2.error);
    const p3 = E.parseExamTitle('考试名称：【】（请修改）');
    assert.ok(p3.error);
});

test('解析校验：占位符按双#处理、仅单#按文本、动态列顺序', () => {
    const buf = buildXlsx({
        title: '考试名称：【测试】',
        students: [
            {name: '张三', ksh: '1001', idCard: '#选填#', className: '#选填#', typeId: '01'},
            {name: '李四', ksh: '1002', idCard: '#abc', className: '1', typeId: '01'}
        ],
        rooms: [
            {typeId: '01', typeName: '#选填#', time: '#选填#', maxRooms: '#选填，默认100#', roomNoLength: '#选填，默认3#', capacity: 20, mergeTag: '#选填#', remark: '#选填#'}
        ]
    });
    const parsed = E.readWorkbook(buf);
    const result = E.validateWorkbook(parsed);
    // 李四的身份证 "#abc" 是单#文本，不做合法性校验，可正常导入；它作为非空身份证参与重复检查
    assert.equal(result.ok, true, JSON.stringify(result.errors));
    assert.equal(result.registrations.length, 2);
    assert.equal(result.configs[0].maxRooms, 100);
    assert.equal(result.configs[0].roomNoLength, 3);
    assert.equal(result.configs[0].typeName, '01');
    assert.equal(result.registrations[0].idCard, '');
});

test('校验：同一人重复同类别报错、同人多科目允许、身份证重复仅不同人报错、班级不一致报错', () => {
    const baseRooms = [{typeId: '01', time: 'T1', capacity: 20}, {typeId: '02', time: 'T2', capacity: 20}];
    // 同人多科目
    let r = readAndValidate({
        students: [
            {name: '张三', ksh: '1001', idCard: '33010120000101001X', className: '1', typeId: '01'},
            {name: '张三', ksh: '1001', idCard: '33010120000101001x', className: '1', typeId: '02'}
        ],
        rooms: baseRooms
    });
    assert.equal(r.result.ok, true, JSON.stringify(r.result.errors));
    assert.equal(r.result.people.length, 1);
    assert.equal(r.result.people[0].registrations.length, 2);
    assert.equal(r.result.people[0].idCard, '33010120000101001X');

    // 同人同类别重复
    r = readAndValidate({
        students: [
            {name: '张三', ksh: '1001', typeId: '01'},
            {name: '张三', ksh: '1001', typeId: '01'}
        ],
        rooms: baseRooms
    });
    assert.equal(r.result.ok, false);
    assert.ok(r.result.errors.some(e => e.message.includes('重复报考')));

    // 身份证不同人重复
    r = readAndValidate({
        students: [
            {name: '张三', ksh: '1001', idCard: '330101200001010010', typeId: '01'},
            {name: '李四', ksh: '1002', idCard: '330101200001010010', typeId: '01'}
        ],
        rooms: baseRooms
    });
    assert.equal(r.result.ok, false);
    assert.ok(r.result.errors.some(e => e.message.includes('身份证号') && e.message.includes('重复')));

    // 同人班级不一致
    r = readAndValidate({
        students: [
            {name: '张三', ksh: '1001', typeId: '01', className: '1'},
            {name: '张三', ksh: '1001', typeId: '02', className: '2'}
        ],
        rooms: baseRooms
    });
    assert.equal(r.result.ok, false);
    assert.ok(r.result.errors.some(e => e.message.includes('班级不一致')));

    // 一空一有自动补全
    r = readAndValidate({
        students: [
            {name: '张三', ksh: '1001', typeId: '01', idCard: '', className: ''},
            {name: '张三', ksh: '1001', typeId: '02', idCard: '330101200001010010', className: '3'}
        ],
        rooms: baseRooms
    });
    assert.equal(r.result.ok, true, JSON.stringify(r.result.errors));
    assert.equal(r.result.people[0].idCard, '330101200001010010');
    assert.equal(r.result.people[0].className, '3');
});

test('校验：同考点同类别多行报错；0考生配置不参与合并时间校验', () => {
    let r = readAndValidate({
        students: [{name: '张三', ksh: '1001', typeId: '01'}],
        rooms: [{typeId: '01', time: 'T1', capacity: 20}, {typeId: '01', time: 'T2', capacity: 20}]
    });
    assert.equal(r.result.ok, false);
    assert.ok(r.result.errors.some(e => e.message.includes('同一考点下类别代码')));

    r = readAndValidate({
        students: [{name: '张三', ksh: '1001', typeId: '01'}],
        rooms: [
            {typeId: '01', time: 'T1', capacity: 20},
            {typeId: '02', time: 'T2', capacity: 20, mergeTag: 'A'}, // 0 考生
            {typeId: '03', time: 'T1', capacity: 20, mergeTag: 'A'}
        ]
    });
    // 03 无考生，忽略；A 组只剩 02? 02也是0考生，全部忽略 → 不应报时间冲突
    assert.equal(r.result.ok, true, JSON.stringify(r.result.errors));
    assert.equal(r.result.configs.length, 1);
});

test('校验：合并标记同考点不同时间报错；性别按倒数第2位字面规则', () => {
    const r = readAndValidate({
        students: [{name: '张三', ksh: '1001', typeId: '01'}],
        rooms: [
            {typeId: '01', time: 'T1', capacity: 20, mergeTag: 'A'},
            {typeId: '02', time: 'T2', capacity: 20, mergeTag: 'A'}
        ]
    });
    // 02 无考生被忽略，剩余 01 单行 → 不报时间冲突；构造两个都有考生的
    assert.equal(r.result.ok, true);
    const r2 = readAndValidate({
        students: [
            {name: '张三', ksh: '1001', typeId: '01'},
            {name: '李四', ksh: '1002', typeId: '02'}
        ],
        rooms: [
            {typeId: '01', time: 'T1', capacity: 20, mergeTag: 'A'},
            {typeId: '02', time: 'T2', capacity: 20, mergeTag: 'A'}
        ]
    });
    assert.equal(r2.result.ok, false);
    assert.ok(r2.result.errors.some(e => e.message.includes('时间') && e.message.includes('不能合并')));

    assert.equal(E.deriveSex('37070219640122039X'), '男'); // 倒数第2位 '9' 奇数 → 男
    assert.equal(E.deriveSex('37070219640122038X'), '女');
    assert.equal(E.deriveSex('abc'), '未知');
    assert.equal(E.deriveSex(''), '未知');
});

test('编排：无标记容量不足报错；容量等于人数允许', () => {
    let r = readAndValidate({
        students: makeStudents('01', 21),
        rooms: [{typeId: '01', time: 'T1', maxRooms: 2, roomNoLength: 3, capacity: 10}]
    });
    assert.equal(r.result.ok, true);
    const a = E.arrange({configs: r.result.configs, random: false});
    assert.equal(a.ok, false);
    assert.ok(a.errors.some(e => e.message.includes('容量不足')));

    r = readAndValidate({
        students: makeStudents('01', 20),
        rooms: [{typeId: '01', time: 'T1', maxRooms: 2, roomNoLength: 3, capacity: 10}]
    });
    const a2 = E.arrange({configs: r.result.configs, random: false});
    assert.equal(a2.ok, true, JSON.stringify(a2.errors));
    assert.equal(a2.rooms.length, 2);
    assert.equal(a2.rooms[0].roomNo, '001');
    assert.equal(a2.rooms[1].roomNo, '002');
    assert.equal(a2.registrations.length, 20);
    assert.equal(a2.registrations.find(x => x.seatNo === 1).roomNo, '001');
});

test('编排：合并尾数试场（首个不足顺延宿主尾数试场）、座位块人数升序、全局编号', () => {
    const students = [
        ...makeStudents('1024', 45, {kshOffset: 0, namePrefix: '高数'}),
        ...makeStudents('13000', 43, {kshOffset: 1000, namePrefix: '英语'})
    ];
    const r = readAndValidate({
        students,
        rooms: [
            {typeId: '1024', typeName: '高等数学', time: 'T1', maxRooms: 3, roomNoLength: 3, capacity: 20, mergeTag: 'A'},
            {typeId: '13000', typeName: '英语专升本', time: 'T1', maxRooms: 2, roomNoLength: 3, capacity: 20, mergeTag: 'A'}
        ]
    });
    assert.equal(r.result.ok, true, JSON.stringify(r.result.errors));
    const a = E.arrange({configs: r.result.configs, random: false});
    assert.equal(a.ok, true, JSON.stringify(a.errors));
    assert.equal(a.rooms.length, 5);
    assert.deepEqual(a.rooms.map(x => x.roomNo), ['001', '002', '003', '004', '005']);
    const host = a.rooms.find(x => x.roomNo === '003');
    assert.equal(host.students.length, 8);
    assert.equal(host.isMerged, true);
    assert.equal(host.ownerTypeId, '1024');
    // 块人数升序：B(13000) 3 人在前 1-3，A(1024) 尾数 5 人在后 4-8
    const bInHost = host.students.filter(s => s.typeId === '13000');
    const aInHost = host.students.filter(s => s.typeId === '1024');
    assert.deepEqual(bInHost.map(s => s.seatNo), [1, 2, 3]);
    assert.deepEqual(aInHost.map(s => s.seatNo), [4, 5, 6, 7, 8]);
    assert.ok(bInHost.every(s => s.roomNo === '003' && s.isMergedIn === true));
    assert.ok(aInHost.every(s => s.roomNo === '003' && s.isMergedIn === false));
    // 13000 自己的试场为 004、005
    assert.deepEqual(a.rooms.find(x => x.roomNo === '004').categoryList.map(c => c.typeId), ['13000']);
    assert.equal(a.rooms.find(x => x.roomNo === '004').students.length, 20);
    assert.equal(a.rooms.find(x => x.roomNo === '005').students.length, 20);
});

test('编排：溢出超过首个尾数余量时按行序拆到多个宿主；溢出超过所有尾数余量报错（即使 N*C 总容量够）', () => {
    // A 先溢出 5，B 尾数余量 17 → 全进 B 尾数
    let r = readAndValidate({
        students: [
            ...makeStudents('A', 45, {kshOffset: 0, namePrefix: '甲'}),
            ...makeStudents('B', 43, {kshOffset: 1000, namePrefix: '乙'})
        ],
        rooms: [
            {typeId: 'A', typeName: '甲类', time: 'T1', maxRooms: 2, roomNoLength: 3, capacity: 20, mergeTag: 'M'},
            {typeId: 'B', typeName: '乙类', time: 'T1', maxRooms: 3, roomNoLength: 3, capacity: 20, mergeTag: 'M'}
        ]
    });
    let a = E.arrange({configs: r.result.configs, random: false});
    assert.equal(a.ok, true, JSON.stringify(a.errors));
    assert.equal(a.rooms.length, 5);
    const host = a.rooms.find(x => x.roomNo === '005');
    assert.equal(host.students.length, 8);
    assert.deepEqual(host.students.filter(s => s.typeId === 'B').map(s => s.seatNo), [1, 2, 3]);
    assert.deepEqual(host.students.filter(s => s.typeId === 'A').map(s => s.seatNo), [4, 5, 6, 7, 8]);

    // 不允许启用空试场：A N=4 但只用了3个（第4个未启用）；B 溢出25 > A 尾数余量15 → 报错
    r = readAndValidate({
        students: [
            ...makeStudents('A', 45, {kshOffset: 0}),
            ...makeStudents('B', 65, {kshOffset: 1000})
        ],
        rooms: [
            {typeId: 'A', time: 'T1', maxRooms: 4, roomNoLength: 3, capacity: 20, mergeTag: 'M'},
            {typeId: 'B', time: 'T1', maxRooms: 2, roomNoLength: 3, capacity: 20, mergeTag: 'M'}
        ]
    });
    a = E.arrange({configs: r.result.configs, random: false});
    assert.equal(a.ok, false);
    const err = a.errors.find(e => e.field === '合并试场');
    assert.ok(err);
    assert.ok(err.message.includes('缺额 10 人'));
    assert.ok(Array.isArray(err.details) && err.details.length === 2);
});

test('编排：标记行 N=0/C=0 允许，全部溢出；0 考生配置忽略；随机在池内', () => {
    let r = readAndValidate({
        students: [
            ...makeStudents('A', 5, {kshOffset: 0, namePrefix: '甲'}),
            ...makeStudents('B', 10, {kshOffset: 100, namePrefix: '乙'})
        ],
        rooms: [
            {typeId: 'A', typeName: '甲', time: 'T1', maxRooms: 0, roomNoLength: 3, capacity: 20, mergeTag: 'M'},
            {typeId: 'B', typeName: '乙', time: 'T1', maxRooms: 1, roomNoLength: 3, capacity: 20, mergeTag: 'M'},
            {typeId: 'C', time: 'T2', maxRooms: 5, capacity: 20}
        ]
    });
    assert.equal(r.result.ok, true, JSON.stringify(r.result.errors));
    assert.equal(r.result.configs.length, 2);
    let a = E.arrange({configs: r.result.configs, random: false});
    assert.equal(a.ok, true, JSON.stringify(a.errors));
    assert.equal(a.rooms.length, 1);
    assert.equal(a.rooms[0].roomNo, '001');
    assert.equal(a.rooms[0].students.length, 15);
    assert.deepEqual(a.rooms[0].students.filter(s => s.typeId === 'A').map(s => s.seatNo), [1, 2, 3, 4, 5]);
    assert.deepEqual(a.rooms[0].students.filter(s => s.typeId === 'B').map(s => s.seatNo), [6, 7, 8, 9, 10, 11, 12, 13, 14, 15]);

    // 随机：同一池内顺序被打乱但全部保留
    a = E.arrange({configs: r.result.configs, random: true, rng: () => 0.1});
    assert.equal(a.ok, true, JSON.stringify(a.errors));
    assert.equal(a.registrations.length, 15);
    assert.equal(a.rooms.length, 1);
});

test('编排：试场号按（考点+时间）编号，宽度取最大长度', () => {
    const r = readAndValidate({
        students: [
            ...makeStudents('A', 20, {kshOffset: 0, namePrefix: '甲'}),
            ...makeStudents('B', 20, {kshOffset: 100, namePrefix: '乙'})
        ],
        rooms: [
            {typeId: 'A', time: 'T1', maxRooms: 2, roomNoLength: 2, capacity: 10},
            {typeId: 'B', time: 'T1', maxRooms: 2, roomNoLength: 4, capacity: 10}
        ]
    });
    const a = E.arrange({configs: r.result.configs, random: false});
    assert.equal(a.ok, true, JSON.stringify(a.errors));
    assert.deepEqual(a.rooms.map(x => x.roomNo), ['0001', '0002', '0003', '0004']);
});

test('照片匹配：大小写不敏感、准考证号/身份证混合、重复警告、忽略非图片', () => {
    const people = [
        {personKey: 'p1', ksh: '25333600101001', idCard: '37070219640122039X', name: '张三'},
        {personKey: 'p2', ksh: '25333600101002', idCard: '440523200611090915', name: '李四'}
    ];
    const files = [
        {name: '25333600101001.JPG', webkitRelativePath: 'dir/a/25333600101001.JPG'},
        {name: '440523200611090915.png', webkitRelativePath: 'x/440523200611090915.png'},
        {name: '37070219640122039x.jpg', webkitRelativePath: 'dup/37070219640122039x.jpg'},
        {name: 'readme.txt', webkitRelativePath: 'readme.txt'},
        {name: 'unknown.jpg', webkitRelativePath: 'unknown.jpg'}
    ];
    const res = E.matchPhotos(people, files);
    assert.equal(res.imageFileCount, 4);
    assert.equal(res.ignoredFileCount, 1);
    assert.equal(res.matchedPeopleCount, 2);
    assert.equal(res.assignments.p1.name, '25333600101001.JPG');
    assert.equal(res.assignments.p2.name, '440523200611090915.png');
    assert.equal(res.duplicateFiles.length, 1);
    assert.equal(res.unmatchedFiles.length, 1);
    assert.equal(res.noPhotoCount, 0);
});

test('准考证分页：2人/页遇超过4科强制单人页且不跨配', () => {
    const mk = (name, count) => ({personKey: name, name, registrations: Array.from({length: count}, (_, i) => ({id: i}))});
    const people = [mk('a', 1), mk('b', 2), mk('c', 5), mk('d', 1), mk('e', 1), mk('f', 1)];
    const pages = E.buildTicketPages(people, 2, 4);
    assert.deepEqual(pages.map(p => [p.kind, p.people.map(x => x ? x.name : null), p.forced]), [
        ['pair', ['a', 'b'], false],
        ['single', ['c'], true],
        ['pair', ['d', 'e'], false],
        ['pair', ['f', null], false]
    ]);
    const forced = E.getForcedSinglePeople(people, 2, 4);
    assert.deepEqual(forced.map(p => p.name), ['c']);
    assert.equal(E.getForcedSinglePeople(people, 1, 4).length, 0);
});

test('导出回填：只改试场号/座位号单元格并保留样式/其他内容', async () => {
    const templatePath = path.join(__dirname, '..', 'files', '考生信息Excel模板.xlsx');
    const bytes = fs.readFileSync(templatePath);
    const JSZip = require('../../../lib/jszip/3.10.1/jszip.min.js');
    const parsed = E.readWorkbook(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength));
    if (!parsed.hasExportColumns) {
        // 模板若缺列则跳过（当前模板应有这两列）
        assert.fail('模板缺少试场号/座位号列');
    }
    // 找一个有样式的数据行：模板清空后第3行仍有样式
    const out = await E.patchWorkbook(bytes, {
        roomNoCol: parsed.studentCols.roomNo,
        seatNoCol: parsed.studentCols.seatNo,
        writes: [{rowNumber: 3, roomNo: '005', seatNo: 12}]
    });
    const zip = await JSZip.loadAsync(out);
    const sheetXml = await zip.file('xl/worksheets/sheet1.xml').async('string');
    assert.ok(sheetXml.includes('r="G3"') && sheetXml.includes('005'));
    assert.ok(sheetXml.includes('r="H3"') && sheetXml.includes('>12<'));
    // 其他文件仍在
    assert.ok(zip.file('xl/styles.xml'));
    assert.ok(zip.file('xl/sharedStrings.xml'));
    // G3/H3 单元格为内联文本且保留了原样式属性 s
    const g3 = sheetXml.match(/<c r="G3"[^>]*>[\s\S]*?<\/c>/);
    const h3 = sheetXml.match(/<c r="H3"[^>]*>[\s\S]*?<\/c>/);
    assert.ok(g3 && g3[0].includes('>005<'), g3 && g3[0]);
    assert.ok(h3 && h3[0].includes('>12<'), h3 && h3[0]);
    assert.ok(/<c r="G3"[^>]*\bs="\d+"/.test(sheetXml));
    // 标题单元格仍保留
    const ssXml = await zip.file('xl/sharedStrings.xml').async('string');
    assert.ok(ssXml.includes('考试名称'));
});

function buildRawXlsx(aoa) {
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, '模板');
    return XLSX.write(wb, {type: 'array', bookType: 'xlsx'});
}

test('解析：字段按名称读取，列顺序调整/插入未知列仍能解析；标题无【】报错', () => {
    const header = [
        '准考证号', '姓名', '类别代码', '班级', '身份证号', '考点代码', '座位号', '未知列', '试场号', '',
        '!分割列!', '',
        '容纳人数', '类别代码', '类别名称', '最大试场数', '试场号长度', '考试时间', '合并试场', '备注', '考点名称', '考点代码', '', '准考证考生必读'
    ];
    const noticeCol = header.length - 1;
    const r3 = [];
    r3[0] = '10001'; r3[1] = '张三'; r3[2] = '01'; r3[3] = '2'; r3[4] = ''; r3[5] = ''; r3[6] = ''; r3[7] = 'ignored'; r3[8] = '';
    while (r3.length < header.length) r3.push('');
    r3[12] = '20'; r3[13] = '01'; r3[14] = '语文'; r3[15] = '2'; r3[16] = '3'; r3[17] = 'T1'; r3[18] = ''; r3[19] = '备注A'; r3[20] = '测试学校'; r3[21] = ''; r3[noticeCol] = '必读文本';
    const buf = buildRawXlsx([['考试名称：【测试标题】'], header, r3]);
    const parsed = E.readWorkbook(buf);
    assert.deepEqual(parsed.structuralErrors, []);
    const v = E.validateWorkbook(parsed);
    assert.equal(v.ok, true, JSON.stringify(v.errors));
    assert.equal(v.title, '测试标题');
    assert.equal(v.examNotice, '必读文本');
    assert.equal(v.registrations[0].name, '张三');
    assert.equal(v.registrations[0].ksh, '10001');
    assert.equal(v.registrations[0].className, '2');
    assert.equal(v.configs[0].capacity, 20);
    assert.equal(v.configs[0].maxRooms, 2);
    assert.equal(v.configs[0].roomNoLength, 3);
    assert.equal(v.configs[0].schoolName, '测试学校');
    assert.equal(v.configs[0].remark, '备注A');

    const badBuf = buildXlsx({title: '没有括号的标题', students: [{name: '张三', ksh: '1', typeId: '01'}], rooms: [{typeId: '01', capacity: 10}]});
    const bad = E.validateWorkbook(E.readWorkbook(badBuf));
    assert.equal(bad.ok, false);
    assert.ok(bad.errors.some(e => e.area === '结构' && e.field === '标题'));
});

test('校验：多考点时考生必须填写并匹配；单考点时自动继承', () => {
    // 多考点
    let r = readAndValidate({
        students: [{name: '张三', ksh: '1001', typeId: '01', schoolId: ''}],
        rooms: [
            {schoolId: '01', schoolName: '学校一', typeId: '01', time: 'T1', capacity: 10},
            {schoolId: '02', schoolName: '学校二', typeId: '01', time: 'T1', capacity: 10}
        ]
    });
    assert.equal(r.result.ok, false);
    assert.ok(r.result.errors.some(e => e.message.includes('考生必须填写考点代码')));

    r = readAndValidate({
        students: [
            {name: '张三', ksh: '1001', typeId: '01', schoolId: '01'},
            {name: '李四', ksh: '1002', typeId: '01', schoolId: '02'}
        ],
        rooms: [
            {schoolId: '01', schoolName: '学校一', typeId: '01', time: 'T1', capacity: 10},
            {schoolId: '02', schoolName: '学校二', typeId: '01', time: 'T1', capacity: 10}
        ]
    });
    assert.equal(r.result.ok, true, JSON.stringify(r.result.errors));
    const a = E.arrange({configs: r.result.configs, random: false});
    assert.equal(a.ok, true, JSON.stringify(a.errors));
    assert.equal(a.rooms.length, 2);
    // 每个考点各自从 001 开始编号
    assert.deepEqual(a.rooms.map(x => x.roomNo), ['001', '001']);

    // 单考点：空继承，填错报错
    r = readAndValidate({
        students: [{name: '张三', ksh: '1001', typeId: '01', schoolId: ''}, {name: '李四', ksh: '1002', typeId: '01', schoolId: '01'}],
        rooms: [{schoolId: '01', schoolName: '学校一', typeId: '01', time: 'T1', capacity: 10}]
    });
    assert.equal(r.result.ok, true, JSON.stringify(r.result.errors));
    assert.ok(r.result.registrations.every(x => x.schoolId === '01'));

    r = readAndValidate({
        students: [{name: '张三', ksh: '1001', typeId: '01', schoolId: '99'}],
        rooms: [{schoolId: '01', schoolName: '学校一', typeId: '01', time: 'T1', capacity: 10}]
    });
    assert.equal(r.result.ok, false);
    assert.ok(r.result.errors.some(e => e.message.includes('不一致')));
});

test('排序：班级纯数字优先数值升序，非数字其次，空值最后；准考证排序兜底', () => {
    assert.ok(E.compareClass('2', '10') < 0);
    assert.ok(E.compareClass('10', '1班') < 0);
    assert.ok(E.compareClass('1班', '') < 0);
    assert.equal(E.compareClass('02', '2'), 0);
    const people = [
        {personKey: 'p1', ksh: '1003', name: '甲', className: '', idCard: ''},
        {personKey: 'p2', ksh: '1002', name: '乙', className: '10', idCard: ''},
        {personKey: 'p3', ksh: '1001', name: '丙', className: '2', idCard: ''},
        {personKey: 'p4', ksh: '1004', name: '丁', className: '1班', idCard: ''}
    ];
    const sorted = E.sortPeople(people, 'className', '');
    assert.deepEqual(sorted.map(p => p.personKey), ['p3', 'p2', 'p4', 'p1']);
});

test('编排：尾数试场合并优先填首个标记尾数试场，不够顺延到下一个尾数试场；块按人数升序', () => {
    const students = [
        ...makeStudents('H1', 25, {kshOffset: 0, namePrefix: '甲'}),
        ...makeStudents('H2', 25, {kshOffset: 1000, namePrefix: '乙'}),
        ...makeStudents('S', 60, {kshOffset: 2000, namePrefix: '丙'})
    ];
    const r = readAndValidate({
        students,
        rooms: [
            {typeId: 'H1', typeName: '宿主一', time: 'T1', maxRooms: 2, roomNoLength: 3, capacity: 20, mergeTag: 'M'},
            {typeId: 'H2', typeName: '宿主二', time: 'T1', maxRooms: 2, roomNoLength: 3, capacity: 20, mergeTag: 'M'},
            {typeId: 'S', typeName: '溢出类', time: 'T1', maxRooms: 2, roomNoLength: 3, capacity: 20, mergeTag: 'M'}
        ]
    });
    assert.equal(r.result.ok, true, JSON.stringify(r.result.errors));
    const a = E.arrange({configs: r.result.configs, random: false});
    assert.equal(a.ok, true, JSON.stringify(a.errors));
    assert.equal(a.rooms.length, 6);
    const room002 = a.rooms.find(x => x.roomNo === '002');
    const room004 = a.rooms.find(x => x.roomNo === '004');
    assert.equal(room002.students.length, 20);
    assert.equal(room004.students.length, 10);
    // 002: 首个尾数试场（H1）容量20 → H1尾数5、H2尾数5、S溢出10，人数升序 H1/H2(5) 在前后 S(10)
    assert.deepEqual(room002.blocks.map(b => [b.typeId, b.count]), [['H1', 5], ['H2', 5], ['S', 10]]);
    // 004: 顺延到下一个尾数试场（H2 原尾数位置），装 S 剩余 10 人
    assert.deepEqual(room004.blocks.map(b => [b.typeId, b.count]), [['S', 10]]);
    const sIn002 = room002.students.filter(s => s.typeId === 'S');
    const sIn004 = room004.students.filter(s => s.typeId === 'S');
    assert.equal(sIn002.length, 10);
    assert.equal(sIn004.length, 10);
    assert.deepEqual(room002.students.map(s => s.seatNo), Array.from({length: 20}, (_, i) => i + 1));
    assert.equal(room002.students[0].typeId, 'H1');
    assert.equal(room002.students[5].typeId, 'H2');
    assert.equal(room002.students[10].typeId, 'S');
    assert.deepEqual(room004.students.map(s => s.seatNo), [1, 2, 3, 4, 5, 6, 7, 8, 9, 10]);
    assert.ok(sIn002.every(s => s.roomNo === '002' && s.isMergedIn));
    assert.ok(sIn004.every(s => s.roomNo === '004' && s.isMergedIn));
});

test('编排：标记类别各自有尾数试场时自动合并（政治/物理教师样例场景）', () => {
    const students = [
        ...makeStudents('3', 34, {kshOffset: 0, namePrefix: '政治'}),
        ...makeStudents('4', 8, {kshOffset: 1000, namePrefix: '物理'})
    ];
    const r = readAndValidate({
        students,
        rooms: [
            {typeId: '3', typeName: '高中政治教师', time: 'T1', maxRooms: 30, roomNoLength: 3, capacity: 30, mergeTag: 'A'},
            {typeId: '4', typeName: '高中物理教师', time: 'T1', maxRooms: 30, roomNoLength: 3, capacity: 30, mergeTag: 'A'}
        ]
    });
    assert.equal(r.result.ok, true, JSON.stringify(r.result.errors));
    const a = E.arrange({configs: r.result.configs, random: false});
    assert.equal(a.ok, true, JSON.stringify(a.errors));
    // 政治 34 人：001 满 30 人，002 尾数 4 人；物理 8 人尾数并入 002，物理不再占试场
    assert.equal(a.rooms.length, 2);
    const room001 = a.rooms.find(x => x.roomNo === '001');
    const room002 = a.rooms.find(x => x.roomNo === '002');
    assert.equal(room001.students.length, 30);
    assert.equal(room002.students.length, 12);
    assert.equal(room002.isMerged, true);
    assert.deepEqual(room002.blocks.map(b => [b.typeId, b.count]), [['3', 4], ['4', 8]]);
    assert.deepEqual(room002.students.map(s => s.seatNo), Array.from({length: 12}, (_, i) => i + 1));
    assert.ok(room002.students.slice(0, 4).every(s => s.typeId === '3'));
    assert.ok(room002.students.slice(4).every(s => s.typeId === '4' && s.roomNo === '002' && s.isMergedIn));
    assert.equal(a.rooms.filter(x => x.ownerTypeId === '4').length, 0);
    assert.equal(a.stats.mergedRoomCount, 1);
    assert.equal(a.stats.spillRegistrations, 8);
});

test('编排：标记行容纳人数为 0 时全部溢出到其他尾数试场', () => {
    const r = readAndValidate({
        students: [
            ...makeStudents('A', 5, {kshOffset: 0, namePrefix: '甲'}),
            ...makeStudents('B', 10, {kshOffset: 100, namePrefix: '乙'})
        ],
        rooms: [
            {typeId: 'A', typeName: '甲', time: 'T1', maxRooms: 2, roomNoLength: 2, capacity: 0, mergeTag: 'M'},
            {typeId: 'B', typeName: '乙', time: 'T1', maxRooms: 1, roomNoLength: 2, capacity: 20, mergeTag: 'M'}
        ]
    });
    assert.equal(r.result.ok, true, JSON.stringify(r.result.errors));
    const a = E.arrange({configs: r.result.configs, random: false});
    assert.equal(a.ok, true, JSON.stringify(a.errors));
    assert.equal(a.rooms.length, 1);
    assert.equal(a.rooms[0].roomNo, '01');
    assert.equal(a.rooms[0].students.length, 15);
    assert.deepEqual(a.rooms[0].blocks.map(b => [b.typeId, b.count]), [['A', 5], ['B', 10]]);
});

test('分页：按物理试场独立分页，每个试场页码从 1 开始', () => {
    const rooms = [
        {key: 'r1', students: Array.from({length: 31}, (_, i) => ({id: i}))},
        {key: 'r2', students: Array.from({length: 20}, (_, i) => ({id: 100 + i}))}
    ];
    const pages = E.paginateRooms(rooms, 30);
    assert.equal(pages.length, 3);
    assert.equal(pages[0].key, 'r1::0');
    assert.equal(pages[0].totalPages, 2);
    assert.equal(pages[1].key, 'r1::1');
    assert.equal(pages[1].totalPages, 2);
    assert.equal(pages[1].students.length, 1);
    assert.equal(pages[2].key, 'r2::0');
    assert.equal(pages[2].totalPages, 1);
});

test('考点地址：紧随考点名称，多个地址警告取首个；无考点名称时保留原始空值供准考证隐藏', () => {
    let r = readAndValidate({
        students: [{name: '张三', ksh: '1001', typeId: '01'}],
        rooms: [
            {schoolId: '01', schoolName: '第一中学', schoolAddress: '地址A', typeId: '01', time: 'T1', capacity: 10},
            {schoolId: '01', schoolName: '第一中学', schoolAddress: '地址B', typeId: '02', time: 'T1', capacity: 10}
        ]
    });
    assert.equal(r.result.ok, true, JSON.stringify(r.result.errors));
    assert.equal(r.result.configs[0].schoolAddress, '地址A');
    assert.equal(r.result.configs[0].schoolNameRaw, '第一中学');
    assert.ok(r.result.warnings.some(w => w.field === '考点地址' && w.message.includes('地址')));
    assert.equal(r.result.schools[0].schoolAddress, '地址A');

    // 无考点名称、有地址：原始名称为空，回退显示名给核对单/桌贴用；准考证据此隐藏考点行
    r = readAndValidate({
        students: [{name: '张三', ksh: '1001', typeId: '01'}],
        rooms: [{schoolId: '01', schoolName: '', schoolAddress: '某地址', typeId: '01', time: 'T1', capacity: 10}]
    });
    assert.equal(r.result.ok, true, JSON.stringify(r.result.errors));
    assert.equal(r.result.configs[0].schoolNameRaw, '');
    assert.equal(r.result.configs[0].schoolName, '01');
    assert.equal(r.result.configs[0].schoolAddress, '某地址');
    const a = E.arrange({configs: r.result.configs, random: false});
    assert.equal(a.ok, true, JSON.stringify(a.errors));
    const reg = a.registrations[0];
    assert.equal(reg.schoolNameRaw, '');
    assert.equal(reg.schoolAddress, '某地址');
    assert.equal(reg.schoolName, '01');
});

test('桌贴布局：新增 1×10 与 1×15，原有布局保留', () => {
    assert.deepEqual(E.DESK_LAYOUT_LIST.map(x => x.key), ['30', '25', '20', '15', '10', '15x1', '18', '20x1', '2x10', '2x15', '2x18', '2x20']);
    assert.equal(E.DESK_LAYOUTS['2x10'].cols, 2);
    assert.equal(E.DESK_LAYOUTS['2x20'].rows, 20);
    assert.equal(E.DESK_LAYOUTS['2x20'].perPage, 40);
    assert.equal(E.DESK_LAYOUTS['18'].rows, 18);
    assert.equal(E.DESK_LAYOUTS['20x1'].cols, 1);
    assert.equal(E.DESK_LAYOUTS['20x1'].rows, 20);
    assert.equal(E.DESK_LAYOUTS['10'].cols, 1);
    assert.equal(E.DESK_LAYOUTS['10'].rows, 10);
    assert.equal(E.DESK_LAYOUTS['10'].perPage, 10);
    assert.equal(E.DESK_LAYOUTS['15x1'].cols, 1);
    assert.equal(E.DESK_LAYOUTS['15x1'].rows, 15);
    assert.equal(E.DESK_LAYOUTS['15x1'].perPage, 15);
    assert.equal(E.DESK_LAYOUTS['15'].cols, 3);
    assert.equal(E.DESK_LAYOUTS['15'].rows, 5);
});

test('合并试场拆分打印：合并/拆分延续编号/拆分重排编号三种模式', () => {
    const r = readAndValidate({
        students: [
            ...makeStudents('A', 8, {kshOffset: 0, namePrefix: '语'}),
            ...makeStudents('B', 10, {kshOffset: 1000, namePrefix: '数'})
        ],
        rooms: [
            {typeId: 'A', typeName: '语文', time: 'T1', maxRooms: 1, roomNoLength: 3, capacity: 20, mergeTag: 'M'},
            {typeId: 'B', typeName: '数学', time: 'T1', maxRooms: 1, roomNoLength: 3, capacity: 20, mergeTag: 'M'}
        ]
    });
    assert.equal(r.result.ok, true, JSON.stringify(r.result.errors));
    const a = E.arrange({configs: r.result.configs, random: false});
    assert.equal(a.ok, true, JSON.stringify(a.errors));
    assert.equal(a.rooms.length, 1);
    const mergedRoom = a.rooms[0];
    assert.equal(mergedRoom.students.length, 18);
    assert.deepEqual(mergedRoom.blocks.map(b => [b.typeId, b.count]), [['A', 8], ['B', 10]]);
    assert.deepEqual(mergedRoom.students.map(s => s.seatNo), Array.from({length: 18}, (_, i) => i + 1));

    // 1) 合并打印：保持原样
    const merged = E.buildPrintRooms(a.rooms, E.MERGED_ROOM_MODES.merged);
    assert.equal(merged.length, 1);
    assert.equal(merged[0].students.length, 18);

    // 2) 拆分·座位号延续：按类别拆成两张，语文 1-8，数学 9-18；各自类别列表仅含自己
    const continuous = E.buildPrintRooms(a.rooms, E.MERGED_ROOM_MODES.splitContinuous);
    assert.equal(continuous.length, 2);
    assert.deepEqual(continuous.map(x => x.categoryList.map(c => c.typeId)), [['A'], ['B']]);
    assert.deepEqual(continuous[0].students.map(s => s.seatNo), [1, 2, 3, 4, 5, 6, 7, 8]);
    assert.deepEqual(continuous[1].students.map(s => s.seatNo), [9, 10, 11, 12, 13, 14, 15, 16, 17, 18]);
    assert.notEqual(continuous[0].key, continuous[1].key);
    const pages = E.paginateRooms(continuous, 30);
    assert.equal(pages.length, 2);
    assert.equal(pages[0].totalPages, 1);
    assert.equal(pages[1].students.length, 10);

    // 3) 拆分·座位号重排：语文 1-8，数学 1-10；报名记录座位号同步
    const renumbered = E.renumberRoomsByCategory(a.rooms, a.registrations);
    assert.deepEqual(renumbered.rooms[0].blocks.map(b => [b.typeId, b.count]), [['A', 8], ['B', 10]]);
    assert.deepEqual(renumbered.rooms[0].blocks[0].students.map(s => s.seatNo), [1, 2, 3, 4, 5, 6, 7, 8]);
    assert.deepEqual(renumbered.rooms[0].blocks[1].students.map(s => s.seatNo), [1, 2, 3, 4, 5, 6, 7, 8, 9, 10]);
    const bRegs = renumbered.registrations.filter(x => x.typeId === 'B').sort((x, y) => x.seatNo - y.seatNo);
    assert.deepEqual(bRegs.map(x => x.seatNo), [1, 2, 3, 4, 5, 6, 7, 8, 9, 10]);
    const aRegs = renumbered.registrations.filter(x => x.typeId === 'A').sort((x, y) => x.seatNo - y.seatNo);
    assert.deepEqual(aRegs.map(x => x.seatNo), [1, 2, 3, 4, 5, 6, 7, 8]);
    const splitRenumber = E.buildPrintRooms(renumbered.rooms, E.MERGED_ROOM_MODES.splitRenumber);
    assert.equal(splitRenumber.length, 2);
    assert.deepEqual(splitRenumber[1].students.map(s => s.seatNo), [1, 2, 3, 4, 5, 6, 7, 8, 9, 10]);

    // 非合并试场三种模式均不拆分、重排不影响
    const normal = readAndValidate({
        students: makeStudents('C', 12, {kshOffset: 2000, namePrefix: '丙'}),
        rooms: [{typeId: 'C', typeName: '英语', time: 'T1', maxRooms: 1, roomNoLength: 3, capacity: 20}]
    });
    const na = E.arrange({configs: normal.result.configs, random: false});
    assert.equal(E.buildPrintRooms(na.rooms, E.MERGED_ROOM_MODES.splitContinuous).length, 1);
    const nr = E.renumberRoomsByCategory(na.rooms, na.registrations);
    assert.deepEqual(nr.rooms[0].students.map(s => s.seatNo), Array.from({length: 12}, (_, i) => i + 1));
    assert.ok(nr.registrations.every(x => x.seatNo >= 1 && x.seatNo <= 12));
});

test('座位号补零：默认两位，三位及以上保持原样；可关闭', () => {
    assert.equal(E.formatSeatNo(1, true), '01');
    assert.equal(E.formatSeatNo(9, true), '09');
    assert.equal(E.formatSeatNo(10, true), '10');
    assert.equal(E.formatSeatNo(100, true), '100');
    assert.equal(E.formatSeatNo('05', true), '05');
    assert.equal(E.formatSeatNo(1, false), '1');
    assert.equal(E.formatSeatNo('', true), '');
});
