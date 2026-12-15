/**
 * MODULE ĐỘC LẬP: XUẤT DS SINH VIÊN THEO GVPB & XUẤT PHIẾU PHẢN BIỆN (3_Phieu_GVPB.docx)
 * Hỗ trợ 3 nguồn linh hoạt:
 *  1. Hội đồng hiện có (tự kích hoạt nếu đã xếp HĐ)
 *  2. Chọn trực tiếp từ DANH_SACH_SV_TOAN_TRUONG lọc theo Khoa / Ngành / Lớp (tự kích hoạt khi chưa có HĐ, GVPB không cần file)
 *  3. Tải lên File Excel Danh sách Phản biện (có file mẫu & đối soát 100% với DS toàn trường)
 */
(function (global) {
    'use strict';

    const DEFAULT_MASTER_PATH = 'sample_files/DANH_SACH_SV_TOAN_TRUONG.xlsx';

    let config = {
        masterFilePath: DEFAULT_MASTER_PATH,
        getUploadedStudents: () => [],
        getHoidongStudentsWithGvpb: null,
        getSelectedKhoa: () => '',
        getNganhCatalog: () => [],
        normalizeLecturerName: (name) => defaultNormalizeLecturer(name),
        normalizeStudentNameKey: (name) => defaultNormalizeStudentName(name),
        generatePhieuGvpbBlob: null,
        getSessionMeta: () => ({})
    };

    let cachedMasterList = null;
    let cachedMasterMap = null;
    let currentSourceMode = 'MASTER_SELECT'; // 'HOIDONG' | 'MASTER_SELECT' | 'UPLOAD_PB'
    let uploadedPbStudents = [];
    let currentGroupedData = [];
    let selectedMssvSet = new Set();

    function defaultNormalizeLecturer(name) {
        let s = String(name || '')
            .normalize('NFC')
            .replace(/\s+/g, ' ')
            .trim()
            .toLowerCase()
            .replace(/oà/g, 'òa').replace(/oá/g, 'óa').replace(/oả/g, 'ỏa').replace(/oã/g, 'õa').replace(/oạ/g, 'ọa')
            .replace(/uỳ/g, 'ùy').replace(/uý/g, 'úy').replace(/uỷ/g, 'ủy').replace(/uỹ/g, 'ũy').replace(/uỵ/g, 'ụy');

        const titleRegex = /^(giáo\s*sư|phó\s*giáo\s*sư|tiến\s*sĩ|thạc\s*sĩ|g\.?s|p\.?g\.?s|t\.?s|th\.?s|n\.?c\.?s|b\.?s|c\.?k\.?i{1,2}|k\.?s|c\.?n|g\.?v)[\s.\-\/]+/i;
        while (titleRegex.test(s)) {
            s = s.replace(titleRegex, '').trim();
        }

        return s.replace(/\s*\(\s*/g, ' (').replace(/\s*\)\s*/g, ')').trim();
    }

    function formatLecturerDisplayName(rawName) {
        let s = String(rawName || '').normalize('NFC').replace(/\s+/g, ' ').trim();
        if (!s) return '';

        const lettersOnly = s.replace(/[^a-zA-ZÀ-ỹ]/g, '');
        if (lettersOnly.length > 0 && lettersOnly === lettersOnly.toUpperCase()) {
            s = s.toLowerCase().replace(/(^|\s|\.)([a-zà-ỹ])/g, (_, sep, ch) => sep + ch.toUpperCase());
            s = s.replace(/\bGs\b/g, 'GS')
                 .replace(/\bPgs\b/g, 'PGS')
                 .replace(/\bTs\b/g, 'TS')
                 .replace(/\bThs\b/g, 'ThS')
                 .replace(/\bNcs\b/g, 'NCS')
                 .replace(/\bKs\b/g, 'KS')
                 .replace(/\bCn\b/g, 'CN')
                 .replace(/\(([a-z])\)/gi, (_, c) => `(${c.toUpperCase()})`);
        }
        s = s.replace(/^(GS|PGS|TS|ThS|NCS|KS|CN)\.?\s*/i, (_, prefix) => {
            const pMap = { gs: 'GS', pgs: 'PGS', ts: 'TS', ths: 'ThS', ncs: 'NCS', ks: 'KS', cn: 'CN' };
            return (pMap[prefix.toLowerCase()] || prefix) + '. ';
        });
        return s.replace(/\s+/g, ' ').trim();
    }

    function compareVietnameseLecturers(nameA, nameB) {
        const parseParts = (raw) => {
            let clean = defaultNormalizeLecturer(raw);
            const suffixMatch = clean.match(/\([^)]*\)/g);
            const suffix = suffixMatch ? suffixMatch.join(' ') : '';
            clean = clean.replace(/\([^)]*\)/g, '').replace(/\s+/g, ' ').trim();

            const parts = clean.split(' ').filter(Boolean);
            return {
                givenName: parts.length > 0 ? parts[parts.length - 1] : '',
                familyMiddle: parts.length > 1 ? parts.slice(0, -1).join(' ') : '',
                suffix
            };
        };

        const a = parseParts(nameA);
        const b = parseParts(nameB);

        const cmpGiven = a.givenName.localeCompare(b.givenName, 'vi');
        if (cmpGiven !== 0) return cmpGiven;

        const cmpFamily = a.familyMiddle.localeCompare(b.familyMiddle, 'vi');
        if (cmpFamily !== 0) return cmpFamily;

        return a.suffix.localeCompare(b.suffix, 'vi');
    }

    function defaultNormalizeStudentName(rawName) {
        return String(rawName || '')
            .normalize('NFC')
            .replace(/\s+/g, ' ')
            .trim()
            .toLowerCase()
            .replace(/oà/g, 'òa').replace(/oá/g, 'óa').replace(/oả/g, 'ỏa').replace(/oã/g, 'õa').replace(/oạ/g, 'ọa')
            .replace(/oè/g, 'òe').replace(/oé/g, 'óe').replace(/oẻ/g, 'ỏe').replace(/oẽ/g, 'õe').replace(/oẹ/g, 'ọe')
            .replace(/uỳ/g, 'ùy').replace(/uý/g, 'úy').replace(/uỷ/g, 'ủy').replace(/uỹ/g, 'ũy').replace(/uỵ/g, 'ụy');
    }

    function normalizeHeader(str) {
        return String(str || '').normalize('NFC').toUpperCase().replace(/\s+/g, ' ').trim();
    }

    function extractMajorCodeFromClass(lop) {
        const clean = normalizeHeader(lop).replace(/^K\d{2}/, '');
        const match = clean.match(/^[A-ZÀ-Ỹ]{2,6}/);
        return match ? match[0] : clean;
    }

    /**
     * Nạp & cache DANH_SACH_SV_TOAN_TRUONG.xlsx
     */
    async function loadMasterSchoolData() {
        if (cachedMasterList && cachedMasterMap) {
            return { list: cachedMasterList, map: cachedMasterMap };
        }

        const res = await fetch(config.masterFilePath);
        if (!res.ok) {
            throw new Error(`Không tìm thấy file dữ liệu gốc (${config.masterFilePath}).`);
        }

        const buf = await res.arrayBuffer();
        const wb = XLSX.read(buf, { type: 'array' });
        const sheet = wb.Sheets[wb.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });

        let headerRowIdx = -1;
        let colMap = { mssv: -1, hoTen: -1, hoTenMerged: false, lop: -1, deTai: -1, gvhd: -1, khoa: -1, nganh: -1 };

        for (let r = 0; r < Math.min(rows.length, 15); r++) {
            const row = rows[r].map(normalizeHeader);
            const idxMssv = row.findIndex(c => c === 'MSSV' || c === 'MÃ SV' || c === 'MÃ SỐ SV' || c === 'MÃ SINH VIÊN');
            const idxHoTen = row.findIndex(c => c.includes('HỌ VÀ TÊN') || c.includes('HỌ TÊN'));
            if (idxMssv !== -1 && idxHoTen !== -1) {
                headerRowIdx = r;
                colMap.mssv = idxMssv;
                colMap.hoTen = idxHoTen;
                if (idxHoTen + 1 < row.length && row[idxHoTen + 1] === '') {
                    colMap.hoTenMerged = true;
                }
                colMap.lop = row.findIndex(c => c === 'LỚP' || c.includes('MÃ LỚP'));
                colMap.deTai = row.findIndex(c => c.includes('ĐỀ TÀI'));
                colMap.gvhd = row.findIndex(c => c.includes('GV HƯỚNG DẪN') || c === 'GVHD' || c.includes('GIẢNG VIÊN HƯỚNG DẪN'));
                colMap.khoa = row.findIndex(c => c === 'KHOA');
                colMap.nganh = row.findIndex(c => c === 'NGÀNH' || c.includes('CHUYÊN NGÀNH'));
                break;
            }
        }

        if (headerRowIdx === -1) {
            throw new Error('Cấu trúc file DANH_SACH_SV_TOAN_TRUONG.xlsx không hợp lệ.');
        }

        const list = [];
        const map = new Map();

        for (let r = headerRowIdx + 1; r < rows.length; r++) {
            const row = rows[r];
            const mssv = String(row[colMap.mssv] || '').trim();
            if (!mssv || !/\d/.test(mssv)) continue;

            const hoDem = String(row[colMap.hoTen] || '').trim();
            const ten = colMap.hoTenMerged ? String(row[colMap.hoTen + 1] || '').trim() : '';
            const hoTen = `${hoDem} ${ten}`.replace(/\s+/g, ' ').trim();
            const lop = colMap.lop !== -1 ? String(row[colMap.lop] || '').trim() : '';
            const nganhRaw = colMap.nganh !== -1 ? String(row[colMap.nganh] || '').trim() : '';
            const maNganh = nganhRaw || extractMajorCodeFromClass(lop);

            const item = {
                mssv,
                hoTen,
                lop,
                nganh: maNganh,
                deTai: colMap.deTai !== -1 ? String(row[colMap.deTai] || '').trim() : '',
                gvhd: colMap.gvhd !== -1 ? String(row[colMap.gvhd] || '').trim() : '',
                khoa: colMap.khoa !== -1 ? String(row[colMap.khoa] || '').trim() : ''
            };
            list.push(item);
            map.set(mssv, item);
        }

        cachedMasterList = list;
        cachedMasterMap = map;
        return { list, map };
    }

    /**
     * Nguồn 1: Quét SV đã gán trong các Hội đồng hiện có (đã sửa selector khớp data-role="Phản biện")
     */
    /**
     * Trích xuất tên Giảng viên Phản biện từ 1 hộp Hội đồng (.box-hoidong)
     * Đã kiểm chứng trên DOM thực tế: [data-role="Phản biện"] nằm trên nút "+ Gán",
     * còn thẻ giảng viên nằm trong khối cha bao quanh nhãn "Phản biện:".
     */
    function extractGvpbNameFromBox(box) {
        const cleanLecturerText = (raw) => {
            return String(raw || '')
                .split('\n')
                .map(s => s.trim())
                .filter(s =>
                    s &&
                    !/^(chủ tịch|phản biện|thư ký)\s*:?$/i.test(s) &&
                    !/^\+\s*gán$/i.test(s) &&
                    !/^(đại học|trường\s*đh|khoa\s|bộ\s*môn|mã\s*:)/i.test(s)
                )[0] || '';
        };

        // Cách 1 (Chính xác nhất theo DOM thực tế): Tìm nhãn "Phản biện:" và đi lên khối cha chứa thẻ giảng viên
        const labelEl = Array.from(box.querySelectorAll('span, label, div, strong, b, p')).find(el => {
            if (el.children.length > 0) return false;
            return /^phản\s*biện\s*:?$/i.test((el.textContent || '').trim());
        });

        if (labelEl) {
            let container = labelEl.parentElement;
            for (let depth = 0; depth < 4 && container && container !== box; depth++) {
                // Nếu khối cha đã chứa cả "Chủ tịch:" hoặc "Thư ký:" thì dừng lại để tránh lấy nhầm người
                const fullText = container.innerText || container.textContent || '';
                if (/chủ\s*tịch\s*:/i.test(fullText) || /thư\s*ký\s*:/i.test(fullText)) {
                    break;
                }

                const card = container.querySelector('.card-item, [data-name]');
                if (card && !card.matches('button')) {
                    const name = card.getAttribute('data-name') || cleanLecturerText(card.innerText || card.textContent);
                    if (name) return name;
                }

                const extracted = cleanLecturerText(fullText);
                if (extracted) return extracted;

                container = container.parentElement;
            }
        }

        // Cách 2: Tìm từ nút [data-role="Phản biện"] đi ngược lên khối bao quanh riêng vai trò Phản biện
        const roleBtn = box.querySelector('[data-role="Phản biện"], [data-role="phanbien"]');
        if (roleBtn) {
            let container = roleBtn.parentElement;
            for (let depth = 0; depth < 3 && container && container !== box; depth++) {
                const fullText = container.innerText || container.textContent || '';
                if (/chủ\s*tịch\s*:/i.test(fullText) || /thư\s*ký\s*:/i.test(fullText)) break;
                const extracted = cleanLecturerText(fullText);
                if (extracted) return extracted;
                container = container.parentElement;
            }
        }

        return '';
    }

    /**
     * Nguồn 1: Quét SV và Giảng viên Phản biện trực tiếp từ các Hội đồng đang hiển thị trong #workspace-hd
     */
    async function extractStudentsFromExistingHoidongs() {
        const customMap = new Map();
        if (typeof config.getHoidongStudentsWithGvpb === 'function') {
            const customList = config.getHoidongStudentsWithGvpb();
            if (Array.isArray(customList)) {
                customList.forEach(item => {
                    const id = String(item.mssv || item.maSV || '').trim();
                    if (id) customMap.set(id, item);
                });
            }
        }

        const uploadedPool = config.getUploadedStudents() || [];
        const uploadedMap = new Map(uploadedPool.map(s => [String(s.mssv || s.maSV || '').trim(), s]));
        let masterMap = new Map();
        try {
            const m = await loadMasterSchoolData();
            masterMap = m.map;
        } catch (e) { /* Bỏ qua nếu không tải được */ }

        const results = [];
        // Ưu tiên lấy đúng các box nằm trong khu vực làm việc chính #workspace-hd (tránh quét nhầm box ẩn ở modal khác)
        let boxes = Array.from(document.querySelectorAll('#workspace-hd .box-hoidong'));
        if (boxes.length === 0) {
            boxes = Array.from(document.querySelectorAll('.box-hoidong')).filter(b => b.offsetParent !== null);
        }

        boxes.forEach((box, idx) => {
            const titleEl = box.querySelector('.hd-title, input[data-field="soHD"], .hd-name, input');
            const soHd = (titleEl?.value || titleEl?.textContent || `Hội đồng ${idx + 1}`).trim();
            const ngayBv = box.querySelector('.hd-date, input[data-field="ngay"], input[type="date"]')?.value?.trim() || '';
            const phong = box.querySelector('.hd-room, input[data-field="phong"]')?.value?.trim() || '';
            const coSo = box.querySelector('.hd-location, select[data-field="coSo"], input[data-field="coSo"]')?.value?.trim() || '';

            const domGvpbName = extractGvpbNameFromBox(box);

            box.querySelectorAll('.dropzone-sv .card-item').forEach(svEl => {
                const mssvAttr = svEl.getAttribute('data-id') || svEl.getAttribute('data-mssv') || '';
                const mssvMatch = mssvAttr || ((svEl.textContent || '').match(/\b\d{8,12}\b/) || [''])[0];
                const mssv = String(mssvMatch).trim();
                if (!mssv) return;

                const cu = customMap.get(mssv) || {};
                const up = uploadedMap.get(mssv) || {};
                const ms = masterMap.get(mssv) || {};

                const gvpbName = (domGvpbName || cu.gvpb || up.gvpb || '').trim();
                const hoTen = (cu.hoTen || up.hoTen || up.hoTenSV || svEl.getAttribute('data-name') || ms.hoTen || '').trim();
                const lop = (cu.lop || up.lop || svEl.getAttribute('data-lop') || ms.lop || '').trim();
                const deTai = (cu.deTai || up.deTai || up.tenDeTai || svEl.getAttribute('data-detai') || ms.deTai || '').trim();
                const gvhd = (cu.gvhd || up.gvhd || svEl.getAttribute('data-gvhd') || ms.gvhd || '').trim();

                results.push({
                    mssv,
                    hoTen,
                    lop,
                    nganh: cu.nganh || up.nganh || ms.nganh || '',
                    deTai,
                    gvhd,
                    gvpb: gvpbName,
                    hoiDong: soHd || cu.hoiDong || '',
                    ngayBaoVe: ngayBv || cu.ngayBaoVe || '',
                    phong: phong || cu.phong || '',
                    coSo: coSo || cu.coSo || '',
                    isConflict: Boolean(gvpbName && gvhd && (defaultNormalizeLecturer(gvpbName) === defaultNormalizeLecturer(gvhd)))
                });
            });
        });

        if (results.length === 0 && customMap.size > 0) {
            return Array.from(customMap.values());
        }

        return results;
    }

    function downloadSamplePhanBienTemplate() {
        const rows = [
            ['STT', 'MÃ SV', 'HỌ VÀ TÊN SINH VIÊN', 'LỚP', 'TÊN ĐỀ TÀI', 'GVHD', 'GVPB'],
            [1, '27216653248', 'Đoàn Văn Đình Nguyên', 'K27CTP', 'Nghiên cứu điều kiện lên men dịch quả dứa...', 'ThS. Huỳnh Ngọc Thành', 'TS. Phan Thị Việt Hà'],
            [2, '28203551349', 'Lê Thanh Tâm', 'K28CTP', '', '', 'ThS. Nguyễn Thị Phúc Lộc']
        ];
        const ws = XLSX.utils.aoa_to_sheet(rows);
        ws['!cols'] = [{ wch: 6 }, { wch: 15 }, { wch: 26 }, { wch: 12 }, { wch: 45 }, { wch: 26 }, { wch: 26 }];
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, 'DS_Phan_Bien');
        XLSX.writeFile(wb, 'File_Mau_Danh_Sach_Phan_Bien.xlsx');
    }

    async function parseAndValidatePhanBienFile(file) {
        const { map: masterMap } = await loadMasterSchoolData();
        const uploadedPool = config.getUploadedStudents() || [];
        const uploadedMap = new Map(uploadedPool.map(s => [String(s.mssv || s.maSV || '').trim(), s]));

        const buf = await file.arrayBuffer();
        const wb = XLSX.read(buf, { type: 'array' });
        const sheet = wb.Sheets[wb.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });

        let headerRowIdx = -1;
        let col = { mssv: -1, hoTen: -1, lop: -1, deTai: -1, gvhd: -1, gvpb: -1 };

        for (let r = 0; r < Math.min(rows.length, 10); r++) {
            const normRow = rows[r].map(normalizeHeader);
            const idxMssv = normRow.findIndex(c => c === 'MÃ SV' || c === 'MSSV' || c === 'MÃ SỐ SV' || c === 'MÃ SINH VIÊN');
            const idxHoTen = normRow.findIndex(c => c.includes('HỌ VÀ TÊN') || c.includes('HỌ TÊN'));
            const idxGvpb = normRow.findIndex(c => c === 'GVPB' || c.includes('PHẢN BIỆN'));

            if (idxMssv !== -1 || idxHoTen !== -1 || idxGvpb !== -1) {
                headerRowIdx = r;
                col.mssv = idxMssv;
                col.hoTen = idxHoTen;
                col.gvpb = idxGvpb;
                col.lop = normRow.findIndex(c => c === 'LỚP' || c.includes('MÃ LỚP'));
                col.deTai = normRow.findIndex(c => c.includes('ĐỀ TÀI'));
                col.gvhd = normRow.findIndex(c => c === 'GVHD' || c.includes('HƯỚNG DẪN'));
                break;
            }
        }

        const missingCols = [];
        if (col.mssv === -1) missingCols.push('Mã SV');
        if (col.hoTen === -1) missingCols.push('Họ và tên Sinh viên');
        if (col.gvpb === -1) missingCols.push('GVPB');

        if (headerRowIdx === -1 || missingCols.length > 0) {
            return {
                ok: false,
                errors: [`File tải lên thiếu cột bắt buộc: <strong>${missingCols.join(', ')}</strong>. Vui lòng tải file mẫu chuẩn!`]
            };
        }

        const errors = [];
        const seenMssv = new Map();
        const validList = [];

        for (let r = headerRowIdx + 1; r < rows.length; r++) {
            const row = rows[r];
            const lineNum = r + 1;
            const mssv = String(row[col.mssv] || '').trim();
            const hoTen = String(row[col.hoTen] || '').trim();
            const gvpb = String(row[col.gvpb] || '').trim();

            if (!mssv && !hoTen && !gvpb) continue;
            if (!mssv) { errors.push(`Dòng ${lineNum}: Thiếu <strong>Mã SV</strong>.`); continue; }
            if (!hoTen) { errors.push(`Dòng ${lineNum} (MSSV ${mssv}): Thiếu <strong>Họ và tên Sinh viên</strong>.`); continue; }
            if (!gvpb) { errors.push(`Dòng ${lineNum} (MSSV ${mssv}): Thiếu thông tin <strong>GVPB</strong>.`); continue; }

            if (seenMssv.has(mssv)) {
                errors.push(`Dòng ${lineNum}: Trùng Mã SV <strong>${mssv}</strong> với dòng ${seenMssv.get(mssv)}.`);
                continue;
            }
            seenMssv.set(mssv, lineNum);

            const masterSv = masterMap.get(mssv);
            if (!masterSv) {
                errors.push(`Dòng ${lineNum}: Mã SV <strong>"${mssv}"</strong> (${hoTen}) không tồn tại trong <code>DANH_SACH_SV_TOAN_TRUONG.xlsx</code>.`);
                continue;
            }

            if (defaultNormalizeStudentName(hoTen) !== defaultNormalizeStudentName(masterSv.hoTen)) {
                errors.push(`Dòng ${lineNum} (MSSV ${mssv}): Sai Họ tên — File ghi <strong>"${hoTen}"</strong> ≠ DS toàn trường ghi <strong>"${masterSv.hoTen}"</strong>.`);
                continue;
            }

            const upSv = uploadedMap.get(mssv) || {};
            const lop = (col.lop !== -1 ? String(row[col.lop] || '').trim() : '') || upSv.lop || masterSv.lop || '';
            const deTai = (col.deTai !== -1 ? String(row[col.deTai] || '').trim() : '') || upSv.deTai || upSv.tenDeTai || masterSv.deTai || '';
            const gvhd = (col.gvhd !== -1 ? String(row[col.gvhd] || '').trim() : '') || upSv.gvhd || masterSv.gvhd || '';

            validList.push({
                mssv, hoTen: masterSv.hoTen, lop, nganh: masterSv.nganh, deTai, gvhd, gvpb,
                hoiDong: upSv.hoiDong || '', ngayBaoVe: upSv.ngayBaoVe || '', phong: upSv.phong || '', coSo: upSv.coSo || '',
                isConflict: Boolean(gvhd && (defaultNormalizeLecturer(gvpb) === defaultNormalizeLecturer(gvhd)))
            });
        }

        if (errors.length > 0) return { ok: false, errors };
        if (validList.length === 0) return { ok: false, errors: ['File không có dòng dữ liệu sinh viên hợp lệ nào!'] };
        return { ok: true, students: validList };
    }

    function groupStudentsByGvpb(students) {
        const map = new Map();
        students.forEach(sv => {
            const rawGvpb = (sv.gvpb || '').trim();
            const key = rawGvpb ? defaultNormalizeLecturer(rawGvpb) : '__NO_GVPB__';
            const displayName = rawGvpb ? formatLecturerDisplayName(rawGvpb) : '⚠️ Chưa gán GVPB';

            if (!map.has(key)) {
                map.set(key, { key, displayName, hasGvpb: Boolean(rawGvpb), students: [] });
            } else if (rawGvpb) {
                const existing = map.get(key);
                if (!/^(GS|PGS|TS|ThS)\./.test(existing.displayName) && /^(GS|PGS|TS|ThS)\./.test(displayName)) {
                    existing.displayName = displayName;
                }
            }
            map.get(key).students.push(sv);
        });

        return Array.from(map.values()).sort((a, b) => {
            if (a.hasGvpb !== b.hasGvpb) return a.hasGvpb ? -1 : 1;
            return compareVietnameseLecturers(a.displayName, b.displayName);
        });
    }

    // =========================================================================
    // GIAO DIỆN MODAL & SỰ KIỆN
    // =========================================================================
    function mountTriggerButton() {
        if (document.getElementById('btnOpenGvpbExportModal')) return true;

        const gvhdBtn = document.getElementById('btnOpenGvhdExportModal');
        const existingExportBtn = gvhdBtn || Array.from(document.querySelectorAll('button')).find(
            b => /Xuất DS|Hồ sơ HĐ|Xuất Bảng/i.test(b.textContent || '')
        );
        const targetBar = existingExportBtn
            ? existingExportBtn.parentElement
            : document.querySelector('.action-bar, #bottomActionBar, .fixed-bottom');

        if (targetBar) {
            const btnHtml = `
                <button type="button" id="btnOpenGvpbExportModal" class="btn btn-outline-danger btn-sm fw-bold">
                    📋 DS SV & Phiếu GVPB
                </button>`;
            if (gvhdBtn) gvhdBtn.insertAdjacentHTML('afterend', btnHtml);
            else targetBar.insertAdjacentHTML('beforeend', btnHtml);

            const btn = document.getElementById('btnOpenGvpbExportModal');
            if (btn) btn.addEventListener('click', openModal);
            return true;
        }
        return false;
    }

    function injectModalAndButton() {
        if (!mountTriggerButton()) {
            const observer = new MutationObserver(() => {
                if (mountTriggerButton()) observer.disconnect();
            });
            observer.observe(document.body, { childList: true, subtree: true });
            setTimeout(() => observer.disconnect(), 2500);
        }

        if (!document.getElementById('modalGvpbExport')) {
            const modalHtml = `
            <div class="modal fade" id="modalGvpbExport" tabindex="-1" aria-hidden="true">
                <div class="modal-dialog modal-xl modal-dialog-centered modal-dialog-scrollable">
                    <div class="modal-content border-0 shadow-lg">
                        <div class="modal-header bg-danger text-white py-2">
                            <h6 class="modal-title fw-bold">📋 DANH SÁCH SV PHẢN BIỆN & XUẤT PHIẾU GVPB (3_Phieu_GVPB)</h6>
                            <button type="button" class="btn-close btn-close-white" data-bs-dismiss="modal" aria-label="Đóng"></button>
                        </div>
                        <div class="modal-body p-2 p-md-3 bg-light">
                            <div class="bg-white p-2 rounded border shadow-sm mb-2">
                                <div class="d-flex flex-wrap align-items-center justify-content-between gap-2">
                                    <div class="btn-group btn-group-sm flex-wrap" role="group">
                                        <input type="radio" class="btn-check" name="gvpbSourceMode" id="radioGvpbFromMaster" value="MASTER_SELECT" checked>
                                        <label class="btn btn-outline-primary fw-bold" for="radioGvpbFromMaster">
                                            🗂️ Chọn từ DS Toàn trường (Lọc Ngành)
                                        </label>

                                        <input type="radio" class="btn-check" name="gvpbSourceMode" id="radioGvpbFromHoidong" value="HOIDONG">
                                        <label class="btn btn-outline-dark fw-bold" for="radioGvpbFromHoidong">
                                            🏛️ Từ Hội đồng hiện có (<span id="badgeCountHdSv">0</span>)
                                        </label>

                                        <input type="radio" class="btn-check" name="gvpbSourceMode" id="radioGvpbFromUpload" value="UPLOAD_PB">
                                        <label class="btn btn-outline-success fw-bold" for="radioGvpbFromUpload">
                                            📤 Tải Excel DS Phản biện
                                        </label>
                                    </div>

                                    <div class="d-flex gap-1">
                                        <button type="button" id="btnExportExcelByGvpb" class="btn btn-outline-success btn-sm fw-bold text-nowrap">
                                            📊 Xuất Excel
                                        </button>
                                        <button type="button" id="btnExportSelectedPhieuGvpb" class="btn btn-danger btn-sm fw-bold text-nowrap" disabled>
                                            📄 Xuất Phiếu GVPB (<span id="countSelectedGvpbSv">0</span>)
                                        </button>
                                    </div>
                                </div>

                                <!-- Panel riêng cho chế độ 2 -->
                                <div id="boxMasterSelectZone" class="row g-2 align-items-end mt-1 pt-2 border-top">
                                    <div class="col-md-4">
                                        <label class="form-label small fw-bold text-primary mb-1">1. Tên Giảng viên Phản biện (in lên phiếu):</label>
                                        <input type="text" id="inputSelfGvpbName" list="datalistAllLecturers" class="form-control form-control-sm fw-bold border-primary" placeholder="Chọn hoặc gõ họ tên GVPB (VD: ThS. Nguyễn Văn A)...">
                                        <datalist id="datalistAllLecturers"></datalist>
                                    </div>
                                    <div class="col-md-4">
                                        <label class="form-label small fw-bold text-muted mb-1">2. Lọc theo Ngành / Mã lớp:</label>
                                        <select id="filterMasterNganhSelect" class="form-select form-select-sm fw-bold">
                                            <option value="__ALL__">-- Tất cả Ngành / Lớp --</option>
                                        </select>
                                    </div>
                                    <div class="col-md-4">
                                        <label class="form-label small fw-bold text-muted mb-1">3. Tìm nhanh SV (MSSV, Tên, Đề tài, GVHD):</label>
                                        <input type="text" id="searchMasterSvInput" class="form-control form-control-sm" placeholder="Nhập từ khóa tìm kiếm...">
                                    </div>
                                </div>

                                <!-- Panel riêng cho chế độ 1 -->
                                <div id="boxHoidongFilterZone" class="d-none row g-2 align-items-end mt-1 pt-2 border-top">
                                    <div class="col-md-6">
                                        <label class="form-label small fw-bold text-muted mb-1">Lọc theo Giảng viên Phản biện trong Hội đồng:</label>
                                        <select id="filterGvpbSelect" class="form-select form-select-sm fw-bold">
                                            <option value="__ALL__">-- Tất cả Giảng viên Phản biện --</option>
                                        </select>
                                    </div>
                                    <div class="col-md-6">
                                        <label class="form-label small fw-bold text-muted mb-1">Tìm nhanh (MSSV, Họ tên, Lớp, Đề tài):</label>
                                        <input type="text" id="searchGvpbSvInput" class="form-control form-control-sm" placeholder="Nhập từ khóa tìm kiếm...">
                                    </div>
                                </div>

                                <!-- Panel riêng cho chế độ 3 -->
                                <div id="boxUploadPhanBienZone" class="d-none mt-2 pt-2 border-top">
                                    <div class="row g-2 align-items-center">
                                        <div class="col-md-7">
                                            <div class="input-group input-group-sm">
                                                <input type="file" id="inputUploadPhanBienExcel" class="form-control" accept=".xlsx,.xls">
                                                <button type="button" id="btnValidateAndLoadPbFile" class="btn btn-success fw-bold">
                                                    ⚡ Rà soát & Nạp file
                                                </button>
                                            </div>
                                        </div>
                                        <div class="col-md-5 text-md-end">
                                            <button type="button" id="btnDownloadSamplePbExcel" class="btn btn-outline-secondary btn-sm fw-bold">
                                                ⬇️ Tải File mẫu DS Phản biện (.xlsx)
                                            </button>
                                        </div>
                                    </div>
                                </div>
                            </div>

                            <div id="gvpbExportAlert" class="alert alert-warning d-none border-2 shadow-sm py-2 px-3 mb-2 small"></div>

                            <div class="d-flex justify-content-between align-items-center bg-white px-3 py-1 rounded border mb-2 small">
                                <div class="form-check mb-0">
                                    <input class="form-check-input" type="checkbox" id="chkSelectAllGvpbSv">
                                    <label class="form-check-label fw-bold text-danger" for="chkSelectAllGvpbSv">
                                        Chọn tất cả sinh viên hợp lệ đang hiển thị
                                    </label>
                                </div>
                                <div class="text-muted">
                                    Đã chọn: <strong id="lblSelectedGvpbSummary" class="text-danger">0</strong> SV (nén chung 1 file)
                                </div>
                            </div>

                            <div class="table-responsive bg-white rounded border shadow-sm" style="max-height: 54vh;">
                                <table class="table table-bordered table-hover table-sm align-middle mb-0 small">
                                    <thead class="table-dark sticky-top">
                                        <tr>
                                            <th class="text-center" style="width: 40px;">Chọn</th>
                                            <th class="text-center" style="width: 44px;">STT</th>
                                            <th style="width: 108px;">MSSV</th>
                                            <th style="width: 170px;">Họ và tên</th>
                                            <th style="width: 88px;">Lớp</th>
                                            <th>Tên đề tài Đồ án Tốt nghiệp</th>
                                            <th style="width: 170px;">GV Hướng dẫn</th>
                                        </tr>
                                    </thead>
                                    <tbody id="tbodyGvpbStudents"></tbody>
                                </table>
                            </div>
                        </div>
                        <div class="modal-footer py-2 bg-white">
                            <button type="button" class="btn btn-secondary btn-sm fw-bold px-3" data-bs-dismiss="modal">Đóng</button>
                        </div>
                    </div>
                </div>
            </div>`;
            document.body.insertAdjacentHTML('beforeend', modalHtml);
        }

        bindEvents();
    }

    function bindEvents() {
        const radioMaster = document.getElementById('radioGvpbFromMaster');
        if (!radioMaster || radioMaster.dataset.bound) return;
        radioMaster.dataset.bound = '1';

        // Fix lỗi cảnh báo accessibility aria-hidden khi đóng Modal Bootstrap
        const modalEl = document.getElementById('modalGvpbExport');
        modalEl?.addEventListener('hide.bs.modal', () => {
            if (document.activeElement && modalEl.contains(document.activeElement)) {
                document.activeElement.blur();
            }
        });

        document.querySelectorAll('input[name="gvpbSourceMode"]').forEach(r => {
            r.addEventListener('change', () => {
                if (r.checked) switchSourceMode(r.value);
            });
        });

        document.getElementById('inputSelfGvpbName').addEventListener('input', renderTable);
        document.getElementById('filterMasterNganhSelect').addEventListener('change', renderTable);
        document.getElementById('searchMasterSvInput').addEventListener('input', renderTable);

        document.getElementById('filterGvpbSelect').addEventListener('change', renderTable);
        document.getElementById('searchGvpbSvInput').addEventListener('input', renderTable);

        document.getElementById('btnDownloadSamplePbExcel').addEventListener('click', downloadSamplePhanBienTemplate);
        document.getElementById('btnValidateAndLoadPbFile').addEventListener('click', async () => {
            const file = document.getElementById('inputUploadPhanBienExcel').files?.[0];
            if (!file) {
                showAlert('Vui lòng chọn tệp Excel Danh sách Phản biện (.xlsx) trước khi bấm Rà soát & Nạp!', 'warning');
                return;
            }
            hideAlert();
            try {
                const res = await parseAndValidatePhanBienFile(file);
                if (!res.ok) {
                    uploadedPbStudents = [];
                    currentGroupedData = [];
                    selectedMssvSet.clear();
                    renderTable();
                    showAlert(`
                        <div class="fw-bold mb-1">⛔ PHÁT HIỆN LỖI DỮ LIỆU — VUI LÒNG SỬA FILE VÀ TẢI LẠI:</div>
                        <ul class="mb-0 ps-3">${res.errors.map(e => `<li>${e}</li>`).join('')}</ul>
                    `, 'danger');
                    return;
                }
                uploadedPbStudents = res.students;
                currentGroupedData = groupStudentsByGvpb(uploadedPbStudents);
                selectedMssvSet.clear();
                populateGvpbDropdown(currentGroupedData);
                renderTable();
            } catch (err) {
                showAlert(`⛔ Lỗi đọc file Excel: ${err.message}`, 'danger');
            }
        });

        document.getElementById('chkSelectAllGvpbSv').addEventListener('change', function () {
            const checked = this.checked;
            document.querySelectorAll('#tbodyGvpbStudents .chk-gvpb-sv:not(:disabled)').forEach(cb => {
                cb.checked = checked;
                if (checked) selectedMssvSet.add(cb.dataset.mssv);
                else selectedMssvSet.delete(cb.dataset.mssv);
            });
            document.querySelectorAll('#tbodyGvpbStudents .chk-gvpb-group:not(:disabled)').forEach(gcb => {
                gcb.checked = checked;
            });
            updateSelectionCounters();
        });

        document.getElementById('btnExportExcelByGvpb').addEventListener('click', exportExcelListByGvpb);
        document.getElementById('btnExportSelectedPhieuGvpb').addEventListener('click', exportSelectedPhieuGvpb);
    }

    function showAlert(htmlMsg, type = 'warning') {
        const el = document.getElementById('gvpbExportAlert');
        el.className = `alert alert-${type} border-2 shadow-sm py-2 px-3 mb-2 small`;
        el.innerHTML = htmlMsg;
        el.classList.remove('d-none');
    }

    function hideAlert() {
        const el = document.getElementById('gvpbExportAlert');
        el.classList.add('d-none');
        el.innerHTML = '';
    }

    function populateGvpbDropdown(groups) {
        const validGroups = groups.filter(g => g.hasGvpb);
        const selectEl = document.getElementById('filterGvpbSelect');
        selectEl.innerHTML = `<option value="__ALL__">-- Tất cả GVPB (${validGroups.length} GV) --</option>` +
            validGroups.map(g => `<option value="${g.key}">${g.displayName} (${g.students.length} SV)</option>`).join('');
    }

    async function switchSourceMode(mode) {
        currentSourceMode = mode;
        hideAlert();
        selectedMssvSet.clear();

        document.getElementById('boxMasterSelectZone').classList.toggle('d-none', mode !== 'MASTER_SELECT');
        document.getElementById('boxHoidongFilterZone').classList.toggle('d-none', mode !== 'HOIDONG');
        document.getElementById('boxUploadPhanBienZone').classList.toggle('d-none', mode !== 'UPLOAD_PB');

        if (mode === 'MASTER_SELECT') {
            try {
                const { list } = await loadMasterSchoolData();
                const selectedKhoa = normalizeHeader(config.getSelectedKhoa());
                const filteredByKhoa = selectedKhoa
                    ? list.filter(sv => !sv.khoa || selectedKhoa.includes(normalizeHeader(sv.khoa)) || normalizeHeader(sv.khoa).includes(selectedKhoa))
                    : list;
                const workingList = filteredByKhoa.length > 0 ? filteredByKhoa : list;

                const majorSet = new Set();
                const lecturerMap = new Map();
                workingList.forEach(sv => {
                    if (sv.nganh) majorSet.add(sv.nganh);
                    if (sv.gvhd) {
                        const lKey = defaultNormalizeLecturer(sv.gvhd);
                        const lDisp = formatLecturerDisplayName(sv.gvhd);
                        if (!lecturerMap.has(lKey)) {
                            lecturerMap.set(lKey, lDisp);
                        } else if (!/^(GS|PGS|TS|ThS)\./.test(lecturerMap.get(lKey)) && /^(GS|PGS|TS|ThS)\./.test(lDisp)) {
                            lecturerMap.set(lKey, lDisp);
                        }
                    }
                });

                const nganhSelect = document.getElementById('filterMasterNganhSelect');
                const prevNganh = nganhSelect.value;
                nganhSelect.innerHTML = `<option value="__ALL__">-- Tất cả Ngành / Lớp (${workingList.length} SV) --</option>` +
                    Array.from(majorSet).sort().map(ng => {
                        const cnt = workingList.filter(s => s.nganh === ng).length;
                        return `<option value="${ng}">Ngành / Khối lớp: ${ng} (${cnt} SV)</option>`;
                    }).join('');
                if (Array.from(majorSet).includes(prevNganh)) nganhSelect.value = prevNganh;

                const dl = document.getElementById('datalistAllLecturers');
                dl.innerHTML = Array.from(lecturerMap.values())
                    .sort(compareVietnameseLecturers)
                    .map(gv => `<option value="${gv}">`).join('');

                currentGroupedData = [{
                    key: '__MASTER_POOL__',
                    displayName: 'Danh sách Sinh viên Toàn trường',
                    hasGvpb: true,
                    students: workingList
                }];
                renderTable();
            } catch (err) {
                showAlert(`⛔ ${err.message}`, 'danger');
            }
        } else if (mode === 'HOIDONG') {
            const hdStudents = await extractStudentsFromExistingHoidongs();
            if (hdStudents.length === 0) {
                currentGroupedData = [];
                renderTable();
                showAlert('ℹ️ Chưa có sinh viên nào được xếp vào Hội đồng. Hãy chọn tab <strong>"🗂️ Chọn từ DS Toàn trường (Lọc Ngành)"</strong> bên trái để tick chọn sinh viên trực tiếp.', 'info');
            } else {
                currentGroupedData = groupStudentsByGvpb(hdStudents);
                populateGvpbDropdown(currentGroupedData);
                renderTable();
            }
        } else if (mode === 'UPLOAD_PB') {
            document.getElementById('boxHoidongFilterZone').classList.toggle('d-none', uploadedPbStudents.length === 0);
            if (uploadedPbStudents.length > 0) {
                currentGroupedData = groupStudentsByGvpb(uploadedPbStudents);
                populateGvpbDropdown(currentGroupedData);
            } else {
                currentGroupedData = [];
            }
            renderTable();
        }
    }

    async function openModal() {
        const modalEl = document.getElementById('modalGvpbExport');
        const modal = bootstrap.Modal.getOrCreateInstance(modalEl);
        modal.show();

        const hdStudents = await extractStudentsFromExistingHoidongs();
        document.getElementById('badgeCountHdSv').textContent = hdStudents.length;

        if (hdStudents.length > 0) {
            document.getElementById('radioGvpbFromHoidong').checked = true;
            await switchSourceMode('HOIDONG');
        } else {
            document.getElementById('radioGvpbFromMaster').checked = true;
            await switchSourceMode('MASTER_SELECT');
        }
    }

    function getFilteredGroups() {
        if (currentSourceMode === 'MASTER_SELECT') {
            const nganhVal = document.getElementById('filterMasterNganhSelect').value;
            const kw = normalizeHeader(document.getElementById('searchMasterSvInput').value);
            const selfGvpbRaw = document.getElementById('inputSelfGvpbName').value.trim();
            const selfGvpbNorm = selfGvpbRaw ? defaultNormalizeLecturer(selfGvpbRaw) : '';

            const pool = currentGroupedData[0]?.students || [];
            const filtered = pool.filter(sv => {
                if (nganhVal !== '__ALL__' && sv.nganh !== nganhVal) return false;
                if (kw) {
                    const hit = normalizeHeader(sv.mssv).includes(kw) ||
                        normalizeHeader(sv.hoTen).includes(kw) ||
                        normalizeHeader(sv.lop).includes(kw) ||
                        normalizeHeader(sv.deTai).includes(kw) ||
                        normalizeHeader(sv.gvhd).includes(kw);
                    if (!hit) return false;
                }
                return true;
            }).map(sv => ({
                ...sv,
                gvpb: selfGvpbRaw,
                isConflict: Boolean(selfGvpbNorm && sv.gvhd && defaultNormalizeLecturer(sv.gvhd) === selfGvpbNorm)
            }));

            return filtered.length > 0 ? [{
                key: '__MASTER_POOL__',
                displayName: selfGvpbRaw ? `GVPB: ${formatLecturerDisplayName(selfGvpbRaw)}` : 'Danh sách SV (Nhập tên GVPB ở ô số 1 phía trên)',
                hasGvpb: true,
                students: filtered
            }] : [];
        }

        const selectedGvpb = document.getElementById('filterGvpbSelect').value;
        const kw = normalizeHeader(document.getElementById('searchGvpbSvInput').value);

        return currentGroupedData
            .filter(g => selectedGvpb === '__ALL__' || g.key === selectedGvpb)
            .map(g => {
                const matchedSvs = kw
                    ? g.students.filter(sv =>
                        normalizeHeader(sv.mssv).includes(kw) ||
                        normalizeHeader(sv.hoTen).includes(kw) ||
                        normalizeHeader(sv.lop).includes(kw) ||
                        normalizeHeader(sv.deTai).includes(kw) ||
                        normalizeHeader(sv.gvhd).includes(kw))
                    : g.students;
                return { ...g, students: matchedSvs };
            })
            .filter(g => g.students.length > 0);
    }

    function renderTable() {
        const tbody = document.getElementById('tbodyGvpbStudents');
        const groups = getFilteredGroups();

        if (groups.length === 0) {
            tbody.innerHTML = `<tr><td colspan="7" class="text-center text-muted py-4">Không tìm thấy sinh viên phù hợp với điều kiện lọc.</td></tr>`;
            updateSelectionCounters();
            return;
        }

        let html = '';
        groups.forEach(group => {
            const disabledGroupAttr = group.hasGvpb ? '' : 'disabled';
            const rowHeaderClass = group.hasGvpb ? 'table-danger' : 'table-warning';
            const selectableSvs = group.students.filter(sv => group.hasGvpb && !sv.isConflict);
            const allGroupChecked = selectableSvs.length > 0 && selectableSvs.every(sv => selectedMssvSet.has(sv.mssv));

            html += `
                <tr class="${rowHeaderClass}">
                    <td class="text-center">
                        <input type="checkbox" class="form-check-input chk-gvpb-group" data-group="${group.key}" ${allGroupChecked ? 'checked' : ''} ${disabledGroupAttr}>
                    </td>
                    <td colspan="6" class="fw-bold ${group.hasGvpb ? 'text-danger' : 'text-dark'}">
                        🧑‍🏫 ${group.displayName} <span class="badge bg-danger ms-1">${group.students.length} SV</span>
                    </td>
                </tr>`;

            group.students.forEach((sv, idx) => {
                const isDisabled = !group.hasGvpb || sv.isConflict;
                if (sv.isConflict && selectedMssvSet.has(sv.mssv)) {
                    selectedMssvSet.delete(sv.mssv);
                }
                const isChecked = !isDisabled && selectedMssvSet.has(sv.mssv);
                const conflictBadge = sv.isConflict
                    ? `<span class="badge bg-danger ms-1" title="Không thể phản biện sinh viên do chính mình hướng dẫn">⚠️ Trùng GVHD</span>`
                    : '';

                html += `
                    <tr class="${sv.isConflict ? 'table-warning text-muted' : ''}">
                        <td class="text-center">
                            <input type="checkbox" class="form-check-input chk-gvpb-sv" data-group="${group.key}" data-mssv="${sv.mssv}" ${isChecked ? 'checked' : ''} ${isDisabled ? 'disabled' : ''}>
                        </td>
                        <td class="text-center">${idx + 1}</td>
                        <td class="fw-semibold">${sv.mssv}</td>
                        <td>${sv.hoTen}${conflictBadge}</td>
                        <td>${sv.lop}</td>
                        <td>${sv.deTai}</td>
                        <td>${sv.gvhd}</td>
                    </tr>`;
            });
        });

        tbody.innerHTML = html;

        tbody.querySelectorAll('.chk-gvpb-group').forEach(gcb => {
            gcb.addEventListener('change', function () {
                const gKey = this.dataset.group;
                const checked = this.checked;
                tbody.querySelectorAll(`.chk-gvpb-sv[data-group="${CSS.escape(gKey)}"]:not(:disabled)`).forEach(cb => {
                    cb.checked = checked;
                    if (checked) selectedMssvSet.add(cb.dataset.mssv);
                    else selectedMssvSet.delete(cb.dataset.mssv);
                });
                updateSelectionCounters();
            });
        });

        tbody.querySelectorAll('.chk-gvpb-sv').forEach(cb => {
            cb.addEventListener('change', function () {
                if (this.checked) selectedMssvSet.add(this.dataset.mssv);
                else selectedMssvSet.delete(this.dataset.mssv);

                const gKey = this.dataset.group;
                const groupCbs = Array.from(tbody.querySelectorAll(`.chk-gvpb-sv[data-group="${CSS.escape(gKey)}"]:not(:disabled)`));
                const gHeaderCb = tbody.querySelector(`.chk-gvpb-group[data-group="${CSS.escape(gKey)}"]`);
                if (gHeaderCb) gHeaderCb.checked = groupCbs.length > 0 && groupCbs.every(item => item.checked);

                updateSelectionCounters();
            });
        });

        updateSelectionCounters();
    }

    function updateSelectionCounters() {
        const count = selectedMssvSet.size;
        document.getElementById('countSelectedGvpbSv').textContent = count;
        document.getElementById('lblSelectedGvpbSummary').textContent = count;
        document.getElementById('btnExportSelectedPhieuGvpb').disabled = (count === 0);

        const visibleCbs = Array.from(document.querySelectorAll('#tbodyGvpbStudents .chk-gvpb-sv:not(:disabled)'));
        const chkAll = document.getElementById('chkSelectAllGvpbSv');
        chkAll.checked = visibleCbs.length > 0 && visibleCbs.every(cb => cb.checked);
    }

    function exportExcelListByGvpb() {
        const groups = getFilteredGroups();
        const rows = [['STT', 'GIẢNG VIÊN PHẢN BIỆN', 'MSSV', 'HỌ VÀ TÊN', 'LỚP', 'TÊN ĐỀ TÀI ĐỒ ÁN TỐT NGHIỆP', 'GV HƯỚNG DẪN']];
        let stt = 1;
        groups.forEach(g => {
            g.students.forEach(sv => {
                if (selectedMssvSet.size > 0 && !selectedMssvSet.has(sv.mssv)) return;
                rows.push([stt++, sv.gvpb || g.displayName, sv.mssv, sv.hoTen, sv.lop, sv.deTai, sv.gvhd]);
            });
        });

        const ws = XLSX.utils.aoa_to_sheet(rows);
        ws['!cols'] = [{ wch: 6 }, { wch: 28 }, { wch: 15 }, { wch: 26 }, { wch: 12 }, { wch: 50 }, { wch: 26 }];
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, 'DS_SV_Theo_GVPB');
        XLSX.writeFile(wb, 'Danh_Sach_SV_Theo_GVPB.xlsx');
    }

    /**
     * Chuẩn hóa dữ liệu mẫu (ArrayBuffer, TypedArray, Blob, Base64) về ArrayBuffer
     */
    async function normalizeToArrayBuffer(data) {
        if (!data) return null;
        if (data instanceof ArrayBuffer) return data;
        if (ArrayBuffer.isView(data)) {
            return data.buffer.slice(data.byteOffset, data.byteOffset + data.byteLength);
        }
        if (data instanceof Blob) return await data.arrayBuffer();
        if (data.buffer instanceof ArrayBuffer) return data.buffer;
        if (data.data) return await normalizeToArrayBuffer(data.data);
        if (typeof data === 'string') {
            const b64 = data.includes('base64,') ? data.split('base64,')[1] : data;
            const bin = atob(b64);
            const bytes = new Uint8Array(bin.length);
            for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
            return bytes.buffer;
        }
        return null;
    }

    /**
     * Tự động dò tìm mẫu 3_Phieu_PB / 3_Phieu_GVPB người dùng đã cập nhật trong phiên làm việc hiện tại
     */
    async function resolveSessionCustomPbTemplateBuffer() {
        console.group('🔍 [GVPB Template Debug] Kiểm tra nguồn mẫu 3_Phieu_PB / 3_Phieu_GVPB');

        // 1. Kiểm tra các module/biến lưu template thường gặp (kể cả Module Templates từ templates.js)
        const candidateStores = {
            'window.TemplatesModule': window.TemplatesModule,
            'window.TemplateManager': window.TemplateManager,
            'window.WordTemplates': window.WordTemplates,
            'window.templates': window.templates,
            'window.customScoringTemplates': window.customScoringTemplates,
            'window.uploadedScoringTemplates': window.uploadedScoringTemplates,
            'window.sessionScoringTemplates': window.sessionScoringTemplates,
            'window.appTemplates': window.appTemplates,
            'window.appState?.customTemplates': window.appState?.customTemplates,
            'window.currentSession?.templates': window.currentSession?.templates
        };

        for (const [storeName, store] of Object.entries(candidateStores)) {
            if (!store) continue;
            console.log(`📦 Phát hiện kho chứa: ${storeName}`, store);

            // Nếu là object/module có hàm getter (VD: getTemplate('3_Phieu_PB'))
            if (typeof store.getTemplate === 'function') {
                const buf = await normalizeToArrayBuffer(
                    store.getTemplate('3_Phieu_PB') || store.getTemplate('3_Phieu_GVPB') || store.getTemplate('phieuPB')
                );
                if (buf) {
                    console.log(`✅ [HIT] Lấy thành công từ ${storeName}.getTemplate() (${buf.byteLength} bytes)`);
                    console.groupEnd();
                    return buf;
                }
            }

            if (store instanceof Map) {
                for (const [k, val] of store.entries()) {
                    if (/(3_phieu_|phieu_?)(gv)?pb/i.test(String(k)) && val) {
                        const buf = await normalizeToArrayBuffer(val);
                        if (buf) {
                            console.log(`✅ [HIT] Lấy thành công từ Map ${storeName}["${k}"] (${buf.byteLength} bytes)`);
                            console.groupEnd();
                            return buf;
                        }
                    }
                }
            } else if (typeof store === 'object') {
                for (const key of Object.keys(store)) {
                    if (/(3_phieu_|phieu_?)(gv)?pb/i.test(key) && store[key]) {
                        const buf = await normalizeToArrayBuffer(store[key]);
                        if (buf) {
                            console.log(`✅ [HIT] Lấy thành công từ ${storeName}.${key} (${buf.byteLength} bytes)`);
                            console.groupEnd();
                            return buf;
                        }
                    }
                }
            }
        }

        // 2. Quét trong input file của các modal tải mẫu (#modalUploadScoringTemplates hoặc #adminPanelModal)
        const fileInputs = Array.from(document.querySelectorAll('#modalUploadScoringTemplates input[type="file"], #adminPanelModal input[type="file"], input[type="file"]'));
        for (const inp of fileInputs) {
            const f = inp.files?.[0];
            const fieldMeta = `${inp.id} ${inp.name} ${inp.dataset.templateKey || ''}`;
            if (f && (/3_phieu_(gv)?pb/i.test(f.name) || /pb|phan.?bien/i.test(fieldMeta))) {
                const buf = await f.arrayBuffer();
                console.log(`✅ [HIT] Lấy trực tiếp từ thẻ <input type="file"> (${f.name} - ${buf.byteLength} bytes)`);
                console.groupEnd();
                return buf;
            }
        }

        // 3. Quét trong sessionStorage / localStorage
        for (const webStore of [sessionStorage, localStorage]) {
            try {
                for (let i = 0; i < webStore.length; i++) {
                    const k = webStore.key(i) || '';
                    if (/(3_phieu_|phieu_?)(gv)?pb/i.test(k)) {
                        const raw = webStore.getItem(k);
                        const buf = await normalizeToArrayBuffer(raw);
                        if (buf) {
                            console.log(`✅ [HIT] Lấy từ Storage["${k}"] (${buf.byteLength} bytes)`);
                            console.groupEnd();
                            return buf;
                        }
                    }
                }
            } catch (e) {}
        }

        console.warn('⚠️ [MISS] Chưa tìm thấy mẫu GVPB cập nhật trong RAM/DOM/Storage -> Sẽ chuyển sang main.js kiểm tra tiếp.');
        console.groupEnd();
        return null;
    }

    async function exportSelectedPhieuGvpb() {
        if (selectedMssvSet.size === 0) return;

        let selfGvpbName = '';
        if (currentSourceMode === 'MASTER_SELECT') {
            selfGvpbName = document.getElementById('inputSelfGvpbName').value.trim();
            if (!selfGvpbName) {
                showAlert('⚠️ Vui lòng chọn hoặc nhập <strong>Tên Giảng viên Phản biện</strong> ở ô số 1 phía trên trước khi xuất phiếu!', 'warning');
                document.getElementById('inputSelfGvpbName').focus();
                return;
            }
        }

        if (typeof config.generatePhieuGvpbBlob !== 'function') {
            alert('Chưa kết nối hàm tạo mẫu 3_Phieu_GVPB.docx trong main.js!');
            return;
        }

        const allStudents = currentGroupedData.flatMap(g => g.students);
        const selectedStudents = allStudents
            .filter(sv => selectedMssvSet.has(sv.mssv))
            .map(sv => ({
                ...sv,
                gvpb: currentSourceMode === 'MASTER_SELECT' ? selfGvpbName : sv.gvpb
            }));

        const customTemplateBuffer = await resolveSessionCustomPbTemplateBuffer();
        const meta = {
            ...(config.getSessionMeta() || {}),
            customTemplateBuffer
        };

        if (selectedStudents.length === 1) {
            const sv = selectedStudents[0];
            const blob = await config.generatePhieuGvpbBlob(sv, meta);
            const safeName = sv.hoTen.replace(/[\\/:*?"<>|]/g, '_');
            triggerDownload(blob, `Phieu_GVPB_${sv.mssv}_${safeName}.docx`);
            return;
        }

        const zip = new JSZip();
        for (const sv of selectedStudents) {
            const blob = await config.generatePhieuGvpbBlob(sv, meta);
            const safeName = sv.hoTen.replace(/[\\/:*?"<>|]/g, '_');
            const safeGvpb = (sv.gvpb || 'GVPB').replace(/[\\/:*?"<>|]/g, '_');
            zip.file(`Phieu_GVPB_${safeGvpb}_${sv.mssv}_${safeName}.docx`, blob);
        }

        const zipSuffix = currentSourceMode === 'MASTER_SELECT'
            ? selfGvpbName.replace(/[\\/:*?"<>|]/g, '_')
            : 'Theo_Lua_Chon';

        const zipBlob = await zip.generateAsync({ type: 'blob' });
        triggerDownload(zipBlob, `Phieu_GVPB_${zipSuffix}.zip`);
    }

    function triggerDownload(blob, filename) {
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = filename;
        document.body.appendChild(a);
        a.click();
        a.remove();
        URL.revokeObjectURL(url);
    }

    global.GvpbExportModule = {
        init(userConfig = {}) {
            config = { ...config, ...userConfig };
            if (document.readyState === 'loading') {
                document.addEventListener('DOMContentLoaded', injectModalAndButton);
            } else {
                injectModalAndButton();
            }
        },
        open: openModal
    };
})(window);
