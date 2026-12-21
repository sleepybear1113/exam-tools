(function () {
    'use strict';

    const E = window.Era2;
    const {createApp, ref, computed, nextTick, watch} = Vue;

    function downloadBlob(blob, filename) {
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = filename;
        document.body.appendChild(a);
        a.click();
        a.remove();
        setTimeout(function () {
            URL.revokeObjectURL(url);
        }, 2000);
    }

    const app = createApp({
        setup() {
            const excelInput = ref(null);
            const photoInput = ref(null);
            const logBox = ref(null);

            const busy = ref(false);
            const fileName = ref('');
            let rawArrayBuffer = null; // 非响应式，保存原始工作簿

            const parsed = ref(null);
            const validation = ref(null);
            const arrangeErrors = ref([]);
            const arrangement = ref(null);

            const activeTab = ref('核对单');
            const logs = ref([]);
            const modal = ref({visible: false, title: '', lines: []});
            const issueFilter = ref('all');

            const excelDragOver = ref(false);
            const photoDragOver = ref(false);

            const rawPhotoFiles = ref([]); // 原始文件对象数组
            const photoMap = ref({});      // personKey -> objectURL
            const photoStats = ref(null);
            const PHOTO_MAX_SIDE = 600;
            const PHOTO_JPEG_QUALITY = 0.82;
            const PHOTO_COMPRESS_CONCURRENCY = 4;
            let photoApplyToken = 0;
            const compressedPhotoCache = new WeakMap();

            // 打印选项
            const checklistWithPhoto = ref(true);
            const photoChecklistLayout = ref('5x6');
            const plainChecklistPerPage = ref(30);
            const showIdCard = ref(false);
            const showSex = ref(false);
            const showSignature = ref(true);
            const mergedRoomMode = ref('merged');
            const mergedRoomModeOptions = E.MERGED_ROOM_MODE_OPTIONS;
            const padSeatNo = ref(true);

            const ticketPerPage = ref(1);
            const ticketWithPhoto = ref(true);
            const ticketPrimarySort = ref('className');
            const ticketSecondarySort = ref('');

            const deskPerPage = ref('30');
            const hideDeskType = ref(false);

            // ---------- 基础工具 ----------
            function log(level, text) {
                const d = new Date();
                const pad = function (n) {
                    return String(n).padStart(2, '0');
                };
                logs.value.push({
                    time: pad(d.getHours()) + ':' + pad(d.getMinutes()) + ':' + pad(d.getSeconds()),
                    level: level,
                    text: text
                });
                if (logs.value.length > 800) logs.value.splice(0, logs.value.length - 800);
                nextTick(function () {
                    if (logBox.value) logBox.value.scrollTop = logBox.value.scrollHeight;
                });
            }

            function clearLogs() {
                logs.value = [];
            }

            function showModal(title, lines) {
                modal.value = {
                    visible: true,
                    title: title,
                    lines: Array.isArray(lines) ? lines : [String(lines)]
                };
            }

            function closeModal() {
                modal.value = Object.assign({}, modal.value, {visible: false});
            }

            // ---------- 计算属性 ----------
            const validationErrorCount = computed(function () {
                if (!validation.value) return 0;
                return validation.value.errors.filter(function (e) {
                    return e.level === 'error';
                }).length;
            });

            const allIssues = computed(function () {
                const list = [];
                if (validation.value) {
                    validation.value.errors.forEach(function (e) {
                        list.push(e);
                    });
                    validation.value.warnings.forEach(function (w) {
                        list.push(w);
                    });
                }
                arrangeErrors.value.forEach(function (e) {
                    list.push(e);
                });
                return list;
            });

            const filteredIssues = computed(function () {
                if (issueFilter.value === 'all') return allIssues.value;
                return allIssues.value.filter(function (i) {
                    return i.level === issueFilter.value;
                });
            });

            const examNameDisplay = computed(function () {
                return (validation.value && validation.value.title) || '考试安排';
            });

            const examNoticeText = computed(function () {
                return (validation.value && validation.value.examNotice) || '';
            });

            const canArrange = computed(function () {
                return !busy.value && !!(validation.value && validation.value.ok);
            });

            const canExport = computed(function () {
                return !busy.value && !!(arrangement.value && arrangement.value.ok);
            });

            const canPrint = computed(function () {
                return !!(arrangement.value && arrangement.value.ok);
            });

            const photoLayoutOptions = computed(function () {
                return Object.keys(E.PHOTO_CHECKLIST_LAYOUTS).map(function (k) {
                    return E.PHOTO_CHECKLIST_LAYOUTS[k];
                });
            });
            const plainPerPageOptions = E.PLAIN_CHECKLIST_PER_PAGE;
            const deskLayoutOptions = E.DESK_LAYOUT_LIST;

            const photoLayoutDef = computed(function () {
                return E.PHOTO_CHECKLIST_LAYOUTS[photoChecklistLayout.value] || E.PHOTO_CHECKLIST_LAYOUTS['5x6'];
            });

            const deskLayoutDef = computed(function () {
                return E.DESK_LAYOUTS[String(deskPerPage.value)] || E.DESK_LAYOUTS['30'];
            });

            const photoGridStyle = computed(function () {
                const d = photoLayoutDef.value;
                return {
                    '--era2-photo-cols': String(d.cols),
                    '--era2-photo-rows': String(d.rows)
                };
            });

            const deskGridStyle = computed(function () {
                const d = deskLayoutDef.value;
                return {
                    '--era2-desk-cols': String(d.cols),
                    '--era2-desk-rows': String(d.rows)
                };
            });

            // 合并试场“座位号重排”全局生效：重新编号后的试场与报名记录
            const effectiveArrangement = computed(function () {
                if (!arrangement.value || !arrangement.value.ok) return null;
                if (mergedRoomMode.value === 'split-renumber') {
                    const res = E.renumberRoomsByCategory(arrangement.value.rooms, arrangement.value.registrations);
                    return Object.assign({}, arrangement.value, {
                        rooms: res.rooms,
                        registrations: res.registrations
                    });
                }
                return arrangement.value;
            });

            // 核对单/桌贴使用的试场视图（合并或按类别拆分）
            const printRooms = computed(function () {
                if (!effectiveArrangement.value) return [];
                return E.buildPrintRooms(effectiveArrangement.value.rooms, mergedRoomMode.value);
            });

            // 编排后的试场（附加照片 URL）
            const arrangedRoomsView = computed(function () {
                if (!effectiveArrangement.value) return [];
                const map = photoMap.value || {};
                return printRooms.value.map(function (room) {
                    return Object.assign({}, room, {
                        students: room.students.map(function (s) {
                            return Object.assign({}, s, {
                                photoUrl: map[s.personKey] || '',
                                sex: s.sex || E.deriveSex(s.idCard)
                            });
                        })
                    });
                });
            });

            // 编排后的人员（报名记录替换为已带考场号/座位号的记录，附加照片 URL）
            const arrangedPeople = computed(function () {
                if (!effectiveArrangement.value) return [];
                const decById = new Map();
                effectiveArrangement.value.registrations.forEach(function (r) {
                    decById.set(r.id, r);
                });
                const map = photoMap.value || {};
                return validation.value.people.map(function (p) {
                    return Object.assign({}, p, {
                        photoUrl: map[p.personKey] || '',
                        registrations: p.registrations.map(function (r) {
                            return decById.get(r.id) || r;
                        })
                    });
                });
            });

            const photoChecklistPages = computed(function () {
                const layout = photoLayoutDef.value;
                const pages = E.paginateRooms(arrangedRoomsView.value, layout.perPage);
                return pages.map(function (page) {
                    const cells = new Array(layout.perPage).fill(null);
                    page.students.forEach(function (s, i) {
                        cells[i] = s;
                    });
                    return Object.assign({}, page, {cells: cells});
                });
            });

            const plainChecklistPages = computed(function () {
                return E.paginateRooms(arrangedRoomsView.value, plainChecklistPerPage.value);
            });

            const plainChecklistColumns = computed(function () {
                const hasId = showIdCard.value;
                const hasSex = showSex.value;
                const cols = [
                    {key: 'seatNo', label: '座位号'},
                    {key: 'name', label: '姓名'},
                    {key: 'ksh', label: '准考证号'}
                ];
                if (hasId) cols.push({key: 'idCard', label: '身份证号'});
                if (hasSex) cols.push({key: 'sex', label: '性别'});
                cols.push({key: 'sign', label: '考生签名'});
                let widths;
                if (hasId && hasSex) widths = [8, 11, 22, 27, 7, 25];
                else if (hasId) widths = [10, 12, 24, 28, 26];
                else if (hasSex) widths = [10, 14, 28, 10, 38];
                else widths = [12, 18, 32, 38];
                return cols.map(function (c, i) {
                    return Object.assign({}, c, {width: widths[i] + '%'});
                });
            });

            const ticketSortedPeople = computed(function () {
                return E.sortPeople(arrangedPeople.value, ticketPrimarySort.value, ticketSecondarySort.value);
            });

            const ticketPages = computed(function () {
                return E.buildTicketPages(ticketSortedPeople.value, ticketPerPage.value, E.TICKET_FORCE_SINGLE_SUBJECT_THRESHOLD);
            });

            const forcedTicketPeople = computed(function () {
                return E.getForcedSinglePeople(ticketSortedPeople.value, ticketPerPage.value, E.TICKET_FORCE_SINGLE_SUBJECT_THRESHOLD);
            });

            const forcedTicketTips = computed(function () {
                return forcedTicketPeople.value.map(function (p) {
                    return p.name + '（' + p.ksh + '）';
                }).join('、');
            });

            const deskPages = computed(function () {
                return E.paginateRooms(arrangedRoomsView.value, deskLayoutDef.value.perPage);
            });

            // ---------- 模板用方法 ----------
            function roomCategoriesText(room) {
                const list = room.categoryList || [];
                return list.map(function (c) {
                    return E.displayType(c.typeId, c.typeName);
                }).join(' / ');
            }

            function checklistTitle(page) {
                let title = examNameDisplay.value + '[' + roomCategoriesText(page.room) + '] 核对单';
                if (page.totalPages > 1) {
                    title += '(' + (page.pageIndex + 1) + '/' + page.totalPages + ')';
                }
                return title;
            }

            function hasPhotoThirdLine(cell) {
                return showIdCard.value && !!cell.idCard;
            }

            function formatSeatNo(value) {
                return E.formatSeatNo(value, padSeatNo.value);
            }

            function plainCellText(student, key) {
                switch (key) {
                    case 'seatNo':
                        return formatSeatNo(student.seatNo);
                    case 'name':
                        return student.name;
                    case 'ksh':
                        return student.ksh;
                    case 'idCard':
                        return student.idCard || '';
                    case 'sex':
                        return student.sex || '未知';
                    case 'sign':
                        return '';
                    default:
                        return '';
                }
            }

            function emptyDeskSlots(page) {
                const total = deskLayoutDef.value.perPage;
                return Math.max(0, total - page.students.length);
            }

            function resetTicketSort() {
                ticketPrimarySort.value = 'className';
                ticketSecondarySort.value = '';
            }

            // ---------- 导入 Excel ----------
            function pickExcel() {
                if (busy.value) return;
                if (excelInput.value) excelInput.value.click();
            }

            function onExcelInputChange(e) {
                const f = e.target.files && e.target.files[0];
                e.target.value = '';
                if (f) handleExcelFile(f);
            }

            function onExcelDrop(e) {
                excelDragOver.value = false;
                const files = e.dataTransfer && e.dataTransfer.files ? Array.from(e.dataTransfer.files) : [];
                if (!files.length) {
                    log('warning', '未检测到拖入的文件');
                    return;
                }
                const file = files.find(function (f) {
                    return /\.xlsx$/i.test(f.name);
                }) || files[0];
                handleExcelFile(file);
            }

            async function handleExcelFile(file) {
                if (!file) return;
                if (!/\.xlsx$/i.test(file.name)) {
                    showModal('文件格式不支持', ['仅支持新版 .xlsx 模板文件，请下载模板并另存为 .xlsx 后重试。']);
                    log('error', '不支持的文件格式：' + file.name);
                    return;
                }
                busy.value = true;
                try {
                    const buf = await file.arrayBuffer();
                    rawArrayBuffer = buf;
                    fileName.value = file.name;

                    const p = E.readWorkbook(buf);
                    parsed.value = p;
                    const v = E.validateWorkbook(p);
                    validation.value = v;
                    arrangement.value = null;
                    arrangeErrors.value = [];
                    activeTab.value = '核对单';

                    log('info', '已读取文件：' + file.name + '（工作表：' + (p.sheetName || '-') + '）');

                    if (v.ok) {
                        const s = v.stats;
                        log('success', '校验通过：唯一考生 ' + s.persons + ' 人，报考 ' + s.registrations + ' 人次，有效类别 ' +
                            s.activeConfigs + ' 个，考点 ' + s.schools + ' 个，合并组 ' + s.mergeGroups + ' 个');
                        if (s.ignoredConfigs > 0) log('info', '有 ' + s.ignoredConfigs + ' 个 0 考生的考场配置已忽略');
                        if (v.warnings.length) log('warning', '存在 ' + v.warnings.length + ' 条警告，请查看校验明细');
                        if (rawPhotoFiles.value.length) {
                            await applyPhotoMatching(rawPhotoFiles.value, {logResult: true});
                        } else {
                            photoApplyToken++;
                            revokePhotoMap();
                            photoStats.value = null;
                        }
                    } else {
                        photoApplyToken++;
                        revokePhotoMap();
                        photoStats.value = null;
                        const errs = v.errors.filter(function (e) {
                            return e.level === 'error';
                        });
                        log('error', '校验未通过：共 ' + errs.length + ' 处错误');
                        const lines = ['共发现 ' + errs.length + ' 处错误，请查看页面下方“校验与编排问题”明细，修正 Excel 后重新导入。'];
                        errs.slice(0, 5).forEach(function (e) {
                            lines.push((e.row ? '第 ' + e.row + ' 行：' : '') + e.message);
                        });
                        if (errs.length > 5) lines.push('……其余 ' + (errs.length - 5) + ' 条请查看明细表');
                        showModal('导入校验未通过', lines);
                    }
                } catch (err) {
                    log('error', '读取 Excel 失败：' + (err && err.message ? err.message : err));
                    showModal('读取 Excel 失败', [(err && err.message ? err.message : String(err))]);
                } finally {
                    busy.value = false;
                }
            }

            // ---------- 照片 ----------
            function revokePhotoMap() {
                const old = photoMap.value || {};
                Object.keys(old).forEach(function (k) {
                    if (old[k]) {
                        try {
                            URL.revokeObjectURL(old[k]);
                        } catch (e) {
                            /* ignore */
                        }
                    }
                });
                photoMap.value = {};
            }

            async function buildPhotoMap(res, token, logResult) {
                const assignments = res.assignments || {};
                const keys = Object.keys(assignments);
                const map = {};
                let compressedCount = 0;
                let cursor = 0;

                async function worker() {
                    while (cursor < keys.length) {
                        const key = keys[cursor++];
                        if (token !== photoApplyToken) return;
                        const item = assignments[key];
                        const rawFile = item && item.file ? item.file : item;
                        let blob = rawFile;
                        try {
                            if (rawFile && typeof rawFile === 'object') {
                                if (compressedPhotoCache.has(rawFile)) {
                                    blob = compressedPhotoCache.get(rawFile);
                                } else {
                                    blob = await E.compressImageFile(rawFile, {
                                        maxSide: PHOTO_MAX_SIDE,
                                        quality: PHOTO_JPEG_QUALITY
                                    });
                                    compressedPhotoCache.set(rawFile, blob);
                                }
                                if (blob && blob !== rawFile) compressedCount++;
                            }
                        } catch (e) {
                            blob = rawFile;
                        }
                        if (token !== photoApplyToken) return;
                        try {
                            map[key] = URL.createObjectURL(blob);
                        } catch (e) {
                            /* ignore */
                        }
                    }
                }

                const workerCount = Math.min(PHOTO_COMPRESS_CONCURRENCY, keys.length);
                const workers = [];
                for (let i = 0; i < workerCount; i++) workers.push(worker());
                await Promise.all(workers);
                if (token !== photoApplyToken) {
                    Object.keys(map).forEach(function (k) {
                        try {
                            URL.revokeObjectURL(map[k]);
                        } catch (e) {
                            /* ignore */
                        }
                    });
                    return null;
                }
                if (logResult && compressedCount > 0) {
                    log('info', '已按打印尺寸压缩照片 ' + compressedCount + ' 张（最长边 ≤ ' + PHOTO_MAX_SIDE + 'px），减小打印/PDF 体积');
                }
                return map;
            }

            async function applyPhotoMatching(files, opts) {
                const options = opts || {};
                rawPhotoFiles.value = (files || []).slice();
                const token = ++photoApplyToken;
                revokePhotoMap();
                if (!validation.value || !validation.value.ok) {
                    photoStats.value = null;
                    return;
                }
                const res = E.matchPhotos(validation.value.people, rawPhotoFiles.value);
                photoStats.value = res;
                if (options.logResult) {
                    log('success', '照片匹配完成：图片 ' + res.imageFileCount + ' 张，已匹配 ' + res.matchedPeopleCount +
                        ' 人，无照片 ' + res.noPhotoCount + ' 人');
                    if (res.unmatchedFiles.length) {
                        log('warning', '有 ' + res.unmatchedFiles.length + ' 个图片文件未匹配到考生（' +
                            res.unmatchedFiles.slice(0, 5).map(function (f) {
                                return f.name;
                            }).join('、') + (res.unmatchedFiles.length > 5 ? ' 等' : '') + '）');
                    }
                    if (res.duplicateFiles.length) {
                        log('warning', '有 ' + res.duplicateFiles.length + ' 个重复照片文件（同一考生多张，已保留首个）');
                    }
                }
                const map = await buildPhotoMap(res, token, !!options.logResult);
                if (map) photoMap.value = map;
            }

            function pickPhotoFolder() {
                if (busy.value) return;
                if (photoInput.value) photoInput.value.click();
            }

            async function onPhotoInputChange(e) {
                const files = Array.from(e.target.files || []);
                e.target.value = '';
                if (!files.length) return;
                if (!validation.value || !validation.value.ok) {
                    rawPhotoFiles.value = files;
                    log('info', '已记录照片文件 ' + files.length + ' 个，导入并校验 Excel 后会自动匹配');
                    return;
                }
                await applyPhotoMatching(files, {logResult: true});
            }

            async function onPhotoDrop(e) {
                photoDragOver.value = false;
                const files = await collectDroppedFiles(e.dataTransfer);
                if (!files.length) {
                    log('warning', '未检测到拖入的图片文件');
                    return;
                }
                if (!validation.value || !validation.value.ok) {
                    rawPhotoFiles.value = files;
                    log('info', '已记录拖入文件 ' + files.length + ' 个，导入并校验 Excel 后会自动匹配');
                    return;
                }
                await applyPhotoMatching(files, {logResult: true});
            }

            async function collectDroppedFiles(dataTransfer) {
                if (!dataTransfer) return [];
                const items = dataTransfer.items ? Array.from(dataTransfer.items) : [];
                const out = [];

                async function walk(entry, prefix) {
                    if (!entry) return;
                    if (entry.isFile) {
                        const file = await new Promise(function (resolve, reject) {
                            entry.file(resolve, reject);
                        });
                        const path = (prefix ? prefix + '/' : '') + file.name;
                        out.push({name: file.name, path: path, webkitRelativePath: path, file: file});
                    } else if (entry.isDirectory) {
                        const reader = entry.createReader();
                        const entries = await new Promise(function (resolve, reject) {
                            const all = [];
                            function readBatch() {
                                reader.readEntries(function (batch) {
                                    if (!batch || !batch.length) resolve(all);
                                    else {
                                        all.push.apply(all, batch);
                                        readBatch();
                                    }
                                }, reject);
                            }
                            readBatch();
                        });
                        const nextPrefix = (prefix ? prefix + '/' : '') + entry.name;
                        for (let i = 0; i < entries.length; i++) {
                            await walk(entries[i], nextPrefix);
                        }
                    }
                }

                const entries = items.map(function (it) {
                    return typeof it.webkitGetAsEntry === 'function' ? it.webkitGetAsEntry() : null;
                }).filter(Boolean);

                if (entries.length) {
                    for (let i = 0; i < entries.length; i++) {
                        await walk(entries[i], '');
                    }
                    return out;
                }
                const files = dataTransfer.files ? Array.from(dataTransfer.files) : [];
                return files.map(function (f) {
                    return {name: f.name, path: f.webkitRelativePath || f.name, file: f};
                });
            }

            // ---------- 编排 ----------
            function doArrange(random) {
                if (!validation.value || !validation.value.ok || busy.value) return;
                if (arrangement.value && arrangement.value.ok) {
                    if (!window.confirm('重新编排将覆盖当前编排结果，是否继续？')) return;
                }
                busy.value = true;
                try {
                    const res = E.arrange({configs: validation.value.configs, random: random});
                    if (!res.ok) {
                        arrangement.value = null;
                        arrangeErrors.value = res.errors || [];
                        log('error', '编排失败：共 ' + arrangeErrors.value.length + ' 处问题');
                        const lines = [];
                        arrangeErrors.value.slice(0, 4).forEach(function (e) {
                            lines.push(e.message);
                            if (e.details && e.details.length) {
                                e.details.forEach(function (d) {
                                    lines.push('  ' + d);
                                });
                            }
                        });
                        if (arrangeErrors.value.length > 4) lines.push('……其余 ' + (arrangeErrors.value.length - 4) + ' 条请查看明细表');
                        showModal('编排失败', lines.length ? lines : ['编排未能完成，请查看校验与编排问题明细。']);
                        return;
                    }
                    arrangement.value = res;
                    arrangeErrors.value = [];
                    log('success', '编排完成（' + (random ? '随机' : '顺序') + '）：共 ' + res.stats.totalRooms + ' 个试场，其中合并试场 ' +
                        res.stats.mergedRoomCount + ' 个，并入合并试场 ' + res.stats.spillRegistrations + ' 人');
                    if (ticketPerPage.value === 2) {
                        nextTick(function () {
                            if (forcedTicketPeople.value.length) {
                                log('warning', '有 ' + forcedTicketPeople.value.length + ' 名考生科目数超过 4 科，2 人/页模式下将强制按 1 人/页单独打印');
                            }
                        });
                    }
                } catch (err) {
                    log('error', '编排异常：' + (err && err.message ? err.message : err));
                    showModal('编排异常', [(err && err.message ? err.message : String(err))]);
                } finally {
                    busy.value = false;
                }
            }

            watch(mergedRoomMode, function (val) {
                if (!arrangement.value || !arrangement.value.ok) return;
                const opt = (E.MERGED_ROOM_MODE_OPTIONS || []).find(function (o) {
                    return o.key === val;
                });
                log('info', '合并试场打印方式已切换为：' + (opt ? opt.label : val));
                if (val === 'split-renumber') {
                    log('info', '座位号已按类别从 1 重新编号，准考证、核对单、桌贴与导出 Excel 同步生效');
                }
            });

            // ---------- 导出 ----------
            async function doExport() {
                if (!canExport.value) return;
                if (!rawArrayBuffer) {
                    showModal('无法导出', ['缺少原始 Excel 文件，请重新导入。']);
                    return;
                }
                if (!parsed.value || !parsed.value.hasExportColumns) {
                    log('error', '导出失败：模板缺少“试场号”或“座位号”列');
                    showModal('无法导出', ['模板考生区缺少“试场号”或“座位号”列，无法回填导出。请保留这两列后重新导入。']);
                    return;
                }
                busy.value = true;
                try {
                    const cols = parsed.value.studentCols;
                    const writes = effectiveArrangement.value.registrations.map(function (r) {
                        return {rowNumber: r.sourceRow, roomNo: r.roomNo, seatNo: formatSeatNo(r.seatNo)};
                    });
                    const bytes = await E.patchWorkbook(rawArrayBuffer, {
                        roomNoCol: cols.roomNo,
                        seatNoCol: cols.seatNo,
                        writes: writes
                    });
                    const blob = new Blob([bytes], {type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
                    const safeTitle = (examNameDisplay.value || '考试编排').replace(/[\\/:*?"<>|]/g, '_').slice(0, 80);
                    downloadBlob(blob, safeTitle + '-编排结果.xlsx');
                    log('success', '已导出 Excel 编排数据（' + writes.length + ' 条考生记录）');
                } catch (err) {
                    log('error', '导出失败：' + (err && err.message ? err.message : err));
                    showModal('导出失败', [(err && err.message ? err.message : String(err))]);
                } finally {
                    busy.value = false;
                }
            }

            function exportIssues() {
                const issues = allIssues.value;
                if (!issues.length) return;
                const rows = [['级别', '行号', '区域', '字段', '当前值', '问题说明']];
                issues.forEach(function (i) {
                    rows.push([
                        i.level === 'error' ? '错误' : '警告',
                        i.row === null || i.row === undefined ? '' : i.row,
                        i.area || '',
                        i.field || '',
                        i.value || '',
                        i.message + (i.details && i.details.length ? '\n' + i.details.join('\n') : '')
                    ]);
                });
                const ws = XLSX.utils.aoa_to_sheet(rows);
                ws['!cols'] = [{wch: 8}, {wch: 8}, {wch: 8}, {wch: 14}, {wch: 24}, {wch: 90}];
                const wb = XLSX.utils.book_new();
                XLSX.utils.book_append_sheet(wb, ws, '问题清单');
                XLSX.writeFile(wb, '导入问题清单.xlsx');
                log('info', '已导出问题清单（' + issues.length + ' 条）');
            }

            // ---------- 打印 ----------
            function ensureImagesLoaded() {
                const imgs = Array.from(document.querySelectorAll('#era2-print-root img'));
                const tasks = imgs.map(function (img) {
                    if (img.complete) {
                        if (typeof img.decode === 'function') {
                            return img.decode().catch(function () {
                            });
                        }
                        return Promise.resolve();
                    }
                    return new Promise(function (resolve) {
                        img.addEventListener('load', resolve, {once: true});
                        img.addEventListener('error', resolve, {once: true});
                    });
                });
                return Promise.all(tasks);
            }

            async function printCurrent() {
                if (!canPrint.value) return;
                try {
                    await nextTick();
                    await ensureImagesLoaded();
                    window.print();
                } catch (e) {
                    window.print();
                }
            }

            return {
                // refs
                excelInput: excelInput,
                photoInput: photoInput,
                logBox: logBox,
                busy: busy,
                fileName: fileName,
                validation: validation,
                arrangement: arrangement,
                activeTab: activeTab,
                logs: logs,
                modal: modal,
                issueFilter: issueFilter,
                excelDragOver: excelDragOver,
                photoDragOver: photoDragOver,
                photoStats: photoStats,

                checklistWithPhoto: checklistWithPhoto,
                photoChecklistLayout: photoChecklistLayout,
                plainChecklistPerPage: plainChecklistPerPage,
                showIdCard: showIdCard,
                showSex: showSex,
                showSignature: showSignature,
                mergedRoomMode: mergedRoomMode,
                mergedRoomModeOptions: mergedRoomModeOptions,
                padSeatNo: padSeatNo,
                ticketPerPage: ticketPerPage,
                ticketWithPhoto: ticketWithPhoto,
                ticketPrimarySort: ticketPrimarySort,
                ticketSecondarySort: ticketSecondarySort,
                deskPerPage: deskPerPage,
                hideDeskType: hideDeskType,

                // computed
                validationErrorCount: validationErrorCount,
                allIssues: allIssues,
                filteredIssues: filteredIssues,
                examNameDisplay: examNameDisplay,
                examNoticeText: examNoticeText,
                canArrange: canArrange,
                canExport: canExport,
                canPrint: canPrint,
                photoLayoutOptions: photoLayoutOptions,
                plainPerPageOptions: plainPerPageOptions,
                deskLayoutOptions: deskLayoutOptions,
                photoGridStyle: photoGridStyle,
                deskGridStyle: deskGridStyle,
                arrangedRoomsView: arrangedRoomsView,
                photoChecklistPages: photoChecklistPages,
                plainChecklistPages: plainChecklistPages,
                plainChecklistColumns: plainChecklistColumns,
                ticketPages: ticketPages,
                forcedTicketPeople: forcedTicketPeople,
                forcedTicketTips: forcedTicketTips,
                deskPages: deskPages,

                // methods
                clearLogs: clearLogs,
                closeModal: closeModal,
                roomCategoriesText: roomCategoriesText,
                checklistTitle: checklistTitle,
                formatSeatNo: formatSeatNo,
                hasPhotoThirdLine: hasPhotoThirdLine,
                plainCellText: plainCellText,
                emptyDeskSlots: emptyDeskSlots,
                resetTicketSort: resetTicketSort,
                pickExcel: pickExcel,
                onExcelInputChange: onExcelInputChange,
                onExcelDrop: onExcelDrop,
                pickPhotoFolder: pickPhotoFolder,
                onPhotoInputChange: onPhotoInputChange,
                onPhotoDrop: onPhotoDrop,
                doArrange: doArrange,
                doExport: doExport,
                exportIssues: exportIssues,
                printCurrent: printCurrent
            };
        }
    });

    app.component('era2-ticket', {
        props: {
            person: {type: Object, required: true},
            withPhoto: {type: Boolean, default: true},
            compact: {type: Boolean, default: false},
            examName: {type: String, default: ''},
            notice: {type: String, default: ''},
            padSeatNo: {type: Boolean, default: true}
        },
        methods: {
            subjectText: function (reg) {
                return E.displayType(reg.typeId, reg.typeName);
            },
            seatText: function (seatNo) {
                return E.formatSeatNo(seatNo, this.padSeatNo);
            }
        },
        template: document.getElementById('era2-ticket-tpl').innerHTML
    });

    app.mount('#era2-app');
})();
