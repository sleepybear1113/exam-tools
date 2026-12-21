(function (root, factory) {
    const api = factory(root);
    if (typeof module === 'object' && module.exports) module.exports = api;
    root.Era2 = Object.assign(root.Era2 || {}, api);
})(typeof globalThis !== 'undefined' ? globalThis : this, function (root) {
    'use strict';

    const IMAGE_EXT_RE = /\.(jpe?g|png|bmp|gif|webp|tiff?)$/i;

    function isImageFile(name) {
        return IMAGE_EXT_RE.test(String(name || ''));
    }

    function filePath(f) {
        if (!f) return '';
        return String(f.webkitRelativePath || f.relativePath || f.path || f.name || '');
    }

    function fileName(f) {
        if (!f) return '';
        return String(f.name || filePath(f).split(/[\\/]/).pop() || '');
    }

    function baseName(name) {
        return String(name || '').replace(/\.[^./\\]+$/, '').trim();
    }

    /**
     * 匹配照片：文件名去扩展名后与准考证号或身份证号匹配，大小写不敏感。
     * files 可为 File 对象或 {name, path/webkitRelativePath} 对象。
     */
    function matchPhotos(people, files) {
        const list = (files || []).slice().sort(function (a, b) {
            return filePath(a).localeCompare(filePath(b), 'zh-CN', {numeric: true});
        });

        const kshMap = new Map();
        const idMap = new Map();
        (people || []).forEach(function (person) {
            const ksh = String(person.ksh || '').trim().toLowerCase();
            const id = String(person.idCard || '').trim().toLowerCase();
            if (ksh && !kshMap.has(ksh)) kshMap.set(ksh, person);
            if (id && !idMap.has(id)) idMap.set(id, person);
        });

        const assignments = {};
        const matchedBy = {};
        const unmatchedFiles = [];
        const duplicateFiles = [];
        let imageFileCount = 0;
        let ignoredFileCount = 0;

        list.forEach(function (file) {
            const name = fileName(file);
            if (!isImageFile(name)) {
                ignoredFileCount++;
                return;
            }
            imageFileCount++;
            const stem = baseName(name).toLowerCase();
            let person = kshMap.get(stem);
            let matchedField = 'ksh';
            if (!person) {
                person = idMap.get(stem);
                matchedField = 'idCard';
            }
            const path = filePath(file);
            if (!person) {
                unmatchedFiles.push({name: name, path: path});
                return;
            }
            if (assignments[person.personKey]) {
                duplicateFiles.push({
                    name: name,
                    path: path,
                    personKey: person.personKey,
                    personName: person.name,
                    personKsh: person.ksh,
                    firstPath: filePath(assignments[person.personKey])
                });
                return;
            }
            assignments[person.personKey] = file;
            matchedBy[person.personKey] = matchedField;
        });

        const peopleCount = (people || []).length;
        const matchedPeopleCount = Object.keys(assignments).length;
        return {
            imageFileCount: imageFileCount,
            ignoredFileCount: ignoredFileCount,
            matchedPeopleCount: matchedPeopleCount,
            noPhotoCount: peopleCount - matchedPeopleCount,
            assignments: assignments,
            matchedBy: matchedBy,
            unmatchedFiles: unmatchedFiles,
            duplicateFiles: duplicateFiles
        };
    }

    /**
     * 按打印尺寸压缩照片（浏览器端）：等比缩放到最长边不超过 maxSide，输出 JPEG。
     * 若压缩结果反而更大、或图片无法解码，则回退原文件；失败不抛出。
     */
    function compressImageFile(file, options) {
        const opt = options || {};
        const maxSide = Math.max(100, Number(opt.maxSide) || 600);
        const quality = Math.min(0.95, Math.max(0.4, Number(opt.quality) || 0.82));
        return new Promise(function (resolve) {
            if (!file || typeof document === 'undefined' || typeof Image === 'undefined' || typeof URL === 'undefined') {
                resolve(file);
                return;
            }
            const url = URL.createObjectURL(file);
            const img = new Image();
            let done = false;
            function finish(result) {
                if (done) return;
                done = true;
                try {
                    URL.revokeObjectURL(url);
                } catch (e) {
                    /* ignore */
                }
                resolve(result);
            }
            img.onload = function () {
                try {
                    const w = img.naturalWidth || img.width;
                    const h = img.naturalHeight || img.height;
                    if (!w || !h) {
                        finish(file);
                        return;
                    }
                    const scale = Math.min(1, maxSide / Math.max(w, h));
                    const tw = Math.max(1, Math.round(w * scale));
                    const th = Math.max(1, Math.round(h * scale));
                    const canvas = document.createElement('canvas');
                    canvas.width = tw;
                    canvas.height = th;
                    const ctx = canvas.getContext('2d');
                    if (!ctx) {
                        finish(file);
                        return;
                    }
                    ctx.fillStyle = '#ffffff';
                    ctx.fillRect(0, 0, tw, th);
                    ctx.drawImage(img, 0, 0, tw, th);
                    if (!canvas.toBlob) {
                        finish(file);
                        return;
                    }
                    canvas.toBlob(function (blob) {
                        if (blob && blob.size && blob.size < file.size) finish(blob);
                        else finish(file);
                    }, 'image/jpeg', quality);
                } catch (e) {
                    finish(file);
                }
            };
            img.onerror = function () {
                finish(file);
            };
            img.src = url;
        });
    }

    return {
        isImageFile: isImageFile,
        matchPhotos: matchPhotos,
        compressImageFile: compressImageFile
    };
});
