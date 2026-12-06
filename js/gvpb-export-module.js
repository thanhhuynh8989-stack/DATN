/**
 * MODULE ĐỘC LẬP: XUẤT DS SINH VIÊN THEO GVPB & XUẤT HÀNG LOẠT PHIẾU GVPB (3_Phieu_GVPB.docx)
 * - Đặt cạnh nút "DS SV & Phiếu GVHD", không ảnh hưởng state hay luồng xử lý hiện có.
 * - Hỗ trợ 2 nguồn: (1) Hội đồng hiện có (đã render/gán) | (2) Upload File Danh sách Phản biện.
 * - Có file Excel mẫu tải về, đối soát 100% Mã SV & Họ tên với DANH_SACH_SV_TOAN_TRUONG.xlsx.
 * - Lọc theo GVPB, tick từng SV / chọn cả nhóm / chọn tất cả và nén chung vào 1 file .ZIP.
 */
(function (global) {
    'use strict';

    const DEFAULT_MASTER_PATH = 'sample_files/DANH_SACH_SV_TOAN_TRUONG.xlsx';

    let config = {
        masterFilePath: DEFAULT_MASTER_PATH,
        getUploadedStudents: () => [],
        getHoidongStudentsWithGvpb: null, // Hàm tùy chọn từ main.js; nếu null sẽ tự quét DOM .box-hoidong
        getSelectedKhoa: () => '',
        normalizeLecturerName: (name) => defaultNormalizeLecturer(name),
        normalizeStudentNameKey: (name) => defaultNormalizeStudentName(name),
        generatePhieuGvpbBlob: null,
        getSessionMeta: () => ({})
    };

    let cachedMasterMap = null;
    let currentSourceMode = 'HOIDONG'; // 'HOIDONG' | 'UPLOAD_PB'
    let uploadedPbStudents = [];
    let currentGroupedData = [];
    let selectedMssvSet = new Set();

    function defaultNormalizeLecturer(name) {
        return String(name || '')
            .normalize('NFC')
            .replace(/^(gs\.?\s*ts\.?|pgs\.?\s*ts\.?|ts\.?|ths\.?|ks\.?|cn\.?|gv\.?)\s+/i, '')
            .replace(/\s+/g, ' ')
            .trim()
            .toLowerCase();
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

    /**
     * Nạp & cache DANH_SACH_SV_TOAN_TRUONG.xlsx (hỗ trợ cả cột HỌ VÀ TÊN merge 2 cột C & D)
     */
    async function getMasterSchoolStudentMap() {
        if (cachedMasterMap) return cachedMasterMap;

        const res = await fetch(config.masterFilePath);
        if (!res.ok) {
            throw new Error(`Không tìm thấy file đối soát gốc (${config.masterFilePath}).`);
        }

        const buf = await res.arrayBuffer();
        const wb = XLSX.read(buf, { type: 'array' });
        const sheet = wb.Sheets[wb.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });

        let headerRowIdx = -1;
        let colMap = { mssv: -1, hoTen: -1, hoTenMerged: false, lop: -1, deTai: -1, gvhd: -1, khoa: -1 };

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
                break;
            }
        }

        if (headerRowIdx === -1) {
            throw new Error('Cấu trúc file DANH_SACH_SV_TOAN_TRUONG.xlsx không hợp lệ.');
        }

        const map = new Map();
        for (let r = headerRowIdx + 1; r < rows.length; r++) {
            const row = rows[r];
            const mssv = String(row[colMap.mssv] || '').trim();
            if (!mssv || !/\d/.test(mssv)) continue;

            const hoDem = String(row[colMap.hoTen] || '').trim();
            const ten = colMap.hoTenMerged ? String(row[colMap.hoTen + 1] || '').trim() : '';
            const hoTen = `${hoDem} ${ten}`.replace(/\s+/g, ' ').trim();

            map.set(mssv, {
                mssv,
                hoTen,
                lop: colMap.lop !== -1 ? String(row[colMap.lop] || '').trim() : '',
                deTai: colMap.deTai !== -1 ? String(row[colMap.deTai] || '').trim() : '',
                gvhd: colMap.gvhd !== -1 ? String(row[colMap.gvhd] || '').trim() : '',
                khoa: colMap.khoa !== -1 ? String(row[colMap.khoa] || '').trim() : ''
            });
        }

        cachedMasterMap = map;
        return map;
    }

    /**
     * Nguồn 1: Quét toàn bộ SV đã gán trong các Hội đồng hiện có (DOM .box-hoidong + làm giàu từ state/master)
     */
    async function extractStudentsFromExistingHoidongs() {
        if (typeof config.getHoidongStudentsWithGvpb === 'function') {
            const customList = config.getHoidongStudentsWithGvpb();
            if (Array.isArray(customList) && customList.length > 0) return customList;
        }

        const uploadedPool = config.getUploadedStudents() || [];
        const uploadedMap = new Map(uploadedPool.map(s => [String(s.mssv || s.maSV || '').trim(), s]));
        let masterMap = new Map();
        try {
            masterMap = await getMasterSchoolStudentMap();
        } catch (e) {
            console.warn('[GVPB Export] Không tải được file toàn trường để làm giàu thông tin:', e);
        }

        const results = [];
        const hdBoxes = document.querySelectorAll('.box-hoidong');

        hdBoxes.forEach((box, idx) => {
            // Lấy tên Hội đồng, Ngày, Phòng, Cơ sở
            const soHd = box.querySelector('input[data-field="soHD"], .hd-name, input')?.value?.trim() || `Hội đồng ${idx + 1}`;
            const ngayBv = box.querySelector('input[data-field="ngay"], input[type="date"]')?.value?.trim() || '';
            const phong = box.querySelector('input[data-field="phong"]')?.value?.trim() || '';
            const coSo = box.querySelector('select[data-field="coSo"], input[data-field="coSo"]')?.value?.trim() || '';

            // Tìm Giảng viên Phản biện trong khung Hội đồng
            let gvpbName = '';
            const pbZone = box.querySelector('[data-role="phanbien"], .dropzone-pb, .slot-phanbien');
            if (pbZone) {
                const card = pbZone.querySelector('.card-item');
                if (card) {
                    gvpbName = (card.getAttribute('data-name') || card.querySelector('.fw-bold, strong')?.textContent || card.textContent || '')
                        .replace(/\(Mã:.*?\)/gi, '')
                        .replace(/✕/g, '')
                        .trim();
                }
            } else {
                // Fallback tìm theo nhãn "Phản biện:"
                const labels = Array.from(box.querySelectorAll('div, span, label, strong'));
                const pbLabel = labels.find(el => /phản biện\s*:/i.test(el.textContent));
                if (pbLabel && pbLabel.parentElement) {
                    const card = pbLabel.parentElement.querySelector('.card-item');
                    if (card) {
                        gvpbName = (card.getAttribute('data-name') || card.textContent || '')
                            .replace(/\(Mã:.*?\)/gi, '').replace(/✕/g, '').trim();
                    }
                }
            }

            // Quét các thẻ SV trong vùng Sinh viên bảo vệ của Hội đồng
            const svCards = box.querySelectorAll('.dropzone-sv .card-item');
            svCards.forEach(svEl => {
                const rawText = svEl.textContent || '';
                const mssvAttr = svEl.getAttribute('data-id') || svEl.getAttribute('data-mssv') || '';
                const mssvMatch = mssvAttr || (rawText.match(/\b\d{8,12}\b/) || [''])[0];
                const mssv = String(mssvMatch).trim();
                if (!mssv) return;

                const up = uploadedMap.get(mssv) || {};
                const ms = masterMap.get(mssv) || {};

                const hoTen = up.hoTen || up.hoTenSV || svEl.getAttribute('data-name') || ms.hoTen || '';
                const lop = up.lop || svEl.getAttribute('data-lop') || ms.lop || '';
                const deTai = up.deTai || up.tenDeTai || svEl.getAttribute('data-detai') || ms.deTai || '';
                const gvhd = up.gvhd || svEl.getAttribute('data-gvhd') || ms.gvhd || '';

                results.push({
                    mssv,
                    hoTen: hoTen.trim(),
                    lop: lop.trim(),
                    deTai: deTai.trim(),
                    gvhd: gvhd.trim(),
                    gvpb: gvpbName,
                    hoiDong: soHd,
                    ngayBaoVe: ngayBv,
                    phong,
                    coSo,
                    isConflict: gvpbName && gvhd && (config.normalizeLecturerName(gvpbName) === config.normalizeLecturerName(gvhd))
                });
            });
        });

        return results;
    }

    /**
     * Tải file Excel mẫu Danh sách Phản biện
     */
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

    /**
     * Đọc, kiểm tra cột bắt buộc & đối soát File Danh sách Phản biện với DANH_SACH_SV_TOAN_TRUONG.xlsx
     */
    async function parseAndValidatePhanBienFile(file) {
        const masterMap = await getMasterSchoolStudentMap();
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

        // Kiểm tra 3 cột bắt buộc
        const missingCols = [];
        if (col.mssv === -1) missingCols.push('Mã SV');
        if (col.hoTen === -1) missingCols.push('Họ và tên Sinh viên');
        if (col.gvpb === -1) missingCols.push('GVPB (Giảng viên phản biện)');

        if (headerRowIdx === -1 || missingCols.length > 0) {
            return {
                ok: false,
                errors: [`File tải lên thiếu cột bắt buộc: <strong>${missingCols.join(', ')}</strong>. Vui lòng tải file mẫu chuẩn và kiểm tra lại!`]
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

            // Bỏ qua dòng trống hoàn toàn
            if (!mssv && !hoTen && !gvpb) continue;

            if (!mssv) {
                errors.push(`Dòng ${lineNum}: Thiếu <strong>Mã SV</strong> (Họ tên: "${hoTen}").`);
                continue;
            }
            if (!hoTen) {
                errors.push(`Dòng ${lineNum} (MSSV ${mssv}): Thiếu <strong>Họ và tên Sinh viên</strong>.`);
                continue;
            }
            if (!gvpb) {
                errors.push(`Dòng ${lineNum} (MSSV ${mssv} - ${hoTen}): Thiếu thông tin <strong>GVPB</strong>.`);
                continue;
            }

            // Kiểm tra trùng MSSV ngay trong file Phản biện
            if (seenMssv.has(mssv)) {
                errors.push(`Dòng ${lineNum}: Trùng lặp Mã SV <strong>${mssv}</strong> (${hoTen}) với dòng ${seenMssv.get(mssv)}.`);
                continue;
            }
            seenMssv.set(mssv, lineNum);

            // Đối soát 100% với DANH_SACH_SV_TOAN_TRUONG.xlsx
            const masterSv = masterMap.get(mssv);
            if (!masterSv) {
                errors.push(`Dòng ${lineNum}: Mã SV <strong>"${mssv}"</strong> (${hoTen}) không tồn tại trong <code>DANH_SACH_SV_TOAN_TRUONG.xlsx</code>.`);
                continue;
            }

            const normInputName = config.normalizeStudentNameKey(hoTen);
            const normMasterName = config.normalizeStudentNameKey(masterSv.hoTen);
            if (normInputName !== normMasterName) {
                errors.push(`Dòng ${lineNum} (MSSV ${mssv}): Sai Họ tên SV — File nạp vào ghi <strong>"${hoTen}"</strong> ≠ Danh sách toàn trường ghi <strong>"${masterSv.hoTen}"</strong>.`);
                continue;
            }

            // Làm giàu thông tin Lớp, Tên đề tài, GVHD từ file đã upload hoặc file toàn trường nếu file PB để trống
            const upSv = uploadedMap.get(mssv) || {};
            const lop = (col.lop !== -1 ? String(row[col.lop] || '').trim() : '') || upSv.lop || masterSv.lop || '';
            const deTai = (col.deTai !== -1 ? String(row[col.deTai] || '').trim() : '') || upSv.deTai || upSv.tenDeTai || masterSv.deTai || '';
            const gvhd = (col.gvhd !== -1 ? String(row[col.gvhd] || '').trim() : '') || upSv.gvhd || masterSv.gvhd || '';

            validList.push({
                mssv,
                hoTen: masterSv.hoTen, // Dùng tên chuẩn hóa dấu thanh từ danh sách toàn trường
                lop,
                deTai,
                gvhd,
                gvpb,
                hoiDong: upSv.hoiDong || '',
                ngayBaoVe: upSv.ngayBaoVe || '',
                phong: upSv.phong || '',
                coSo: upSv.coSo || '',
                isConflict: gvhd && (config.normalizeLecturerName(gvpb) === config.normalizeLecturerName(gvhd))
            });
        }

        if (errors.length > 0) {
            return { ok: false, errors };
        }
        if (validList.length === 0) {
            return { ok: false, errors: ['File Danh sách Phản biện không có dòng dữ liệu sinh viên hợp lệ nào!'] };
        }

        return { ok: true, students: validList };
    }

    function groupStudentsByGvpb(students) {
        const map = new Map();
        students.forEach(sv => {
            const rawGvpb = (sv.gvpb || '').trim();
            const key = rawGvpb ? config.normalizeLecturerName(rawGvpb) : '__NO_GVPB__';
            const displayName = rawGvpb || '⚠️ Chưa gán Giảng viên Phản biện trong Hội đồng';

            if (!map.has(key)) {
                map.set(key, { key, displayName, hasGvpb: Boolean(rawGvpb), students: [] });
            }
            map.get(key).students.push(sv);
        });

        return Array.from(map.values()).sort((a, b) => {
            if (a.hasGvpb !== b.hasGvpb) return a.hasGvpb ? -1 : 1;
            return a.displayName.localeCompare(b.displayName, 'vi');
        });
    }

    // =========================================================================
    // GIAO DIỆN MODAL & SỰ KIỆN
    // =========================================================================
    function mountTriggerButton() {
        if (document.getElementById('btnOpenGvpbExportModal')) return true;

        // Ưu tiên đặt ngay cạnh nút "DS SV & Phiếu GVHD" nếu đã có, hoặc trên thanh tác vụ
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
            if (gvhdBtn) {
                gvhdBtn.insertAdjacentHTML('afterend', btnHtml);
            } else {
                targetBar.insertAdjacentHTML('beforeend', btnHtml);
            }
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
                            <h6 class="modal-title fw-bold">📋 DANH SÁCH SINH VIÊN THEO GVPB & XUẤT PHIẾU PHẢN BIỆN (3_Phieu_GVPB)</h6>
                            <button type="button" class="btn-close btn-close-white" data-bs-dismiss="modal" aria-label="Đóng"></button>
                        </div>
                        <div class="modal-body p-3 bg-light">
                            <!-- Khối chọn nguồn dữ liệu -->
                            <div class="card border shadow-sm mb-2">
                                <div class="card-body p-2">
                                    <div class="d-flex flex-wrap align-items-center justify-content-between gap-2">
                                        <div class="fw-bold small text-dark">1. Chọn nguồn dữ liệu Giảng viên Phản biện:</div>
                                        <div class="btn-group btn-group-sm" role="group">
                                            <input type="radio" class="btn-check" name="gvpbSourceMode" id="radioGvpbFromHoidong" value="HOIDONG" checked>
                                            <label class="btn btn-outline-primary fw-bold" for="radioGvpbFromHoidong">
                                                🏛️ Lấy từ Hội đồng hiện có (đã nạp / đã gán)
                                            </label>

                                            <input type="radio" class="btn-check" name="gvpbSourceMode" id="radioGvpbFromUpload" value="UPLOAD_PB">
                                            <label class="btn btn-outline-success fw-bold" for="radioGvpbFromUpload">
                                                📤 Tải lên File Danh sách Phản biện
                                            </label>
                                        </div>
                                    </div>

                                    <!-- Khu vực Upload File Danh sách Phản biện (ẩn khi chọn Hội đồng hiện có) -->
                                    <div id="boxUploadPhanBienZone" class="d-none mt-2 pt-2 border-top">
                                        <div class="row g-2 align-items-center">
                                            <div class="col-md-7">
                                                <div class="input-group input-group-sm">
                                                    <input type="file" id="inputUploadPhanBienExcel" class="form-control" accept=".xlsx,.xls">
                                                    <button type="button" id="btnValidateAndLoadPbFile" class="btn btn-success fw-bold">
                                                        ⚡ Rà soát & Nạp DS Phản biện
                                                    </button>
                                                </div>
                                                <div class="form-text small">
                                                    Bắt buộc: <strong>Mã SV, Họ và tên Sinh viên, GVPB</strong>. Không bắt buộc: Lớp, Tên đề tài, GVHD (tự bổ sung từ DS toàn trường).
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
                            </div>

                            <!-- Khung báo lỗi đối soát / cảnh báo -->
                            <div id="gvpbExportAlert" class="alert alert-danger d-none border-2 shadow-sm mb-2 small"></div>

                            <!-- Khu vực lọc & bảng chọn sinh viên -->
                            <div id="gvpbExportWorkspace">
                                <div class="row g-2 align-items-center bg-white p-2 rounded border shadow-sm mb-2">
                                    <div class="col-md-4">
                                        <label class="form-label small fw-bold text-muted mb-1">Lọc theo Giảng viên Phản biện (GVPB):</label>
                                        <select id="filterGvpbSelect" class="form-select form-select-sm fw-bold">
                                            <option value="__ALL__">-- Tất cả Giảng viên Phản biện --</option>
                                        </select>
                                    </div>
                                    <div class="col-md-4">
                                        <label class="form-label small fw-bold text-muted mb-1">Tìm nhanh (MSSV, Họ tên, Lớp, Đề tài):</label>
                                        <input type="text" id="searchGvpbSvInput" class="form-control form-control-sm" placeholder="Nhập từ khóa tìm kiếm...">
                                    </div>
                                    <div class="col-md-4 text-md-end">
                                        <div class="mb-1">
                                            <span id="badgeGvpbDataSource" class="badge bg-info text-dark">Nguồn: Hội đồng hiện có</span>
                                        </div>
                                        <div class="d-flex justify-content-md-end gap-1 flex-wrap">
                                            <button type="button" id="btnExportExcelByGvpb" class="btn btn-outline-success btn-sm fw-bold">
                                                📊 Xuất Excel DS PB
                                            </button>
                                            <button type="button" id="btnExportSelectedPhieuGvpb" class="btn btn-danger btn-sm fw-bold" disabled>
                                                📄 Xuất Phiếu GVPB (<span id="countSelectedGvpbSv">0</span>)
                                            </button>
                                        </div>
                                    </div>
                                </div>

                                <!-- Thanh chọn tất cả -->
                                <div class="d-flex justify-content-between align-items-center bg-white px-3 py-2 rounded border mb-2 small">
                                    <div class="form-check mb-0">
                                        <input class="form-check-input" type="checkbox" id="chkSelectAllGvpbSv">
                                        <label class="form-check-label fw-bold text-danger" for="chkSelectAllGvpbSv">
                                            Chọn tất cả sinh viên hợp lệ đang hiển thị
                                        </label>
                                    </div>
                                    <div class="text-muted">
                                        Đã chọn: <strong id="lblSelectedGvpbSummary" class="text-danger">0</strong> sinh viên (nén chung vào 1 file)
                                    </div>
                                </div>

                                <!-- Bảng danh sách nhóm theo GVPB -->
                                <div class="table-responsive bg-white rounded border shadow-sm" style="max-height: 46vh;">
                                    <table class="table table-bordered table-hover table-sm align-middle mb-0 small">
                                        <thead class="table-dark sticky-top">
                                            <tr>
                                                <th class="text-center" style="width: 42px;">Chọn</th>
                                                <th class="text-center" style="width: 46px;">STT</th>
                                                <th style="width: 110px;">MSSV</th>
                                                <th style="width: 175px;">Họ và tên</th>
                                                <th style="width: 90px;">Lớp</th>
                                                <th>Tên đề tài Đồ án Tốt nghiệp</th>
                                                <th style="width: 175px;">GV Hướng dẫn</th>
                                            </tr>
                                        </thead>
                                        <tbody id="tbodyGvpbStudents"></tbody>
                                    </table>
                                </div>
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
        const radioHd = document.getElementById('radioGvpbFromHoidong');
        const radioUp = document.getElementById('radioGvpbFromUpload');
        if (!radioHd || radioHd.dataset.bound) return;
        radioHd.dataset.bound = '1';

        radioHd.addEventListener('change', () => {
            if (radioHd.checked) switchSourceMode('HOIDONG');
        });
        radioUp.addEventListener('change', () => {
            if (radioUp.checked) switchSourceMode('UPLOAD_PB');
        });

        document.getElementById('btnDownloadSamplePbExcel').addEventListener('click', downloadSamplePhanBienTemplate);

        document.getElementById('btnValidateAndLoadPbFile').addEventListener('click', async () => {
            const fileInput = document.getElementById('inputUploadPhanBienExcel');
            const file = fileInput.files?.[0];
            if (!file) {
                showAlert('Vui lòng chọn tệp Excel Danh sách Phản biện (.xlsx) trước khi bấm Rà soát & Nạp!');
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
                        <div class="fw-bold mb-1">⛔ PHÁT HIỆN LỖI DỮ LIỆU — VUI LÒNG CHỈNH SỬA FILE VÀ TẢI LẠI:</div>
                        <ul class="mb-0 ps-3">${res.errors.map(e => `<li>${e}</li>`).join('')}</ul>
                    `);
                    return;
                }
                uploadedPbStudents = res.students;
                refreshDataAndUI(uploadedPbStudents, `🟢 Nguồn: File DS Phản biện đã tải lên (${uploadedPbStudents.length} SV)`);
            } catch (err) {
                showAlert(`⛔ Lỗi đọc file Excel: ${err.message}`);
            }
        });

        document.getElementById('filterGvpbSelect').addEventListener('change', renderTable);
        document.getElementById('searchGvpbSvInput').addEventListener('input', renderTable);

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

    function showAlert(htmlMsg) {
        const el = document.getElementById('gvpbExportAlert');
        el.innerHTML = htmlMsg;
        el.classList.remove('d-none');
    }

    function hideAlert() {
        const el = document.getElementById('gvpbExportAlert');
        el.classList.add('d-none');
        el.innerHTML = '';
    }

    async function switchSourceMode(mode) {
        currentSourceMode = mode;
        hideAlert();
        selectedMssvSet.clear();

        const uploadBox = document.getElementById('boxUploadPhanBienZone');
        if (mode === 'HOIDONG') {
            uploadBox.classList.add('d-none');
            const hdStudents = await extractStudentsFromExistingHoidongs();
            if (hdStudents.length === 0) {
                currentGroupedData = [];
                renderTable();
                showAlert('⚠️ Chưa có Sinh viên nào được xếp vào các Hội đồng hiện tại. Bạn có thể chuyển sang tab <strong>"📤 Tải lên File Danh sách Phản biện"</strong> bên trên để nạp danh sách phản biện từ Excel.');
            } else {
                refreshDataAndUI(hdStudents, `🔵 Nguồn: Hội đồng hiện có (${hdStudents.length} SV)`);
            }
        } else {
            uploadBox.classList.remove('d-none');
            if (uploadedPbStudents.length > 0) {
                refreshDataAndUI(uploadedPbStudents, `🟢 Nguồn: File DS Phản biện đã tải lên (${uploadedPbStudents.length} SV)`);
            } else {
                currentGroupedData = [];
                renderTable();
            }
        }
    }

    function refreshDataAndUI(students, badgeText) {
        currentGroupedData = groupStudentsByGvpb(students);
        selectedMssvSet.clear();

        const badge = document.getElementById('badgeGvpbDataSource');
        badge.textContent = badgeText;

        const validGroups = currentGroupedData.filter(g => g.hasGvpb);
        const selectEl = document.getElementById('filterGvpbSelect');
        selectEl.innerHTML = `<option value="__ALL__">-- Tất cả GVPB (${validGroups.length} GV) --</option>` +
            validGroups.map(g => `<option value="${g.key}">${g.displayName} (${g.students.length} SV)</option>`).join('');

        renderTable();
    }

    async function openModal() {
        const modalEl = document.getElementById('modalGvpbExport');
        const modal = bootstrap.Modal.getOrCreateInstance(modalEl);
        modal.show();

        const hdStudents = await extractStudentsFromExistingHoidongs();
        if (hdStudents.length > 0) {
            document.getElementById('radioGvpbFromHoidong').checked = true;
            await switchSourceMode('HOIDONG');
        } else {
            document.getElementById('radioGvpbFromUpload').checked = true;
            await switchSourceMode('UPLOAD_PB');
        }
    }

    function getFilteredGroups() {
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
            tbody.innerHTML = `<tr><td colspan="7" class="text-center text-muted py-4">Chưa có dữ liệu sinh viên phản biện để hiển thị.</td></tr>`;
            updateSelectionCounters();
            return;
        }

        let html = '';
        groups.forEach(group => {
            const disabledAttr = group.hasGvpb ? '' : 'disabled';
            const rowHeaderClass = group.hasGvpb ? 'table-danger' : 'table-warning';
            const allGroupChecked = group.hasGvpb && group.students.every(sv => selectedMssvSet.has(sv.mssv));

            html += `
                <tr class="${rowHeaderClass}">
                    <td class="text-center">
                        <input type="checkbox" class="form-check-input chk-gvpb-group" data-group="${group.key}" ${allGroupChecked ? 'checked' : ''} ${disabledAttr}>
                    </td>
                    <td colspan="6" class="fw-bold ${group.hasGvpb ? 'text-danger' : 'text-dark'}">
                        🧑‍🏫 GVPB: ${group.displayName} <span class="badge bg-danger ms-1">${group.students.length} SV</span>
                    </td>
                </tr>`;

            group.students.forEach((sv, idx) => {
                const isChecked = group.hasGvpb && selectedMssvSet.has(sv.mssv);
                const conflictBadge = sv.isConflict
                    ? `<span class="badge bg-danger ms-1" title="Vi phạm: GVPB trùng GVHD">⚠️ Trùng GVHD</span>`
                    : '';
                html += `
                    <tr class="${sv.isConflict ? 'table-warning' : ''}">
                        <td class="text-center">
                            <input type="checkbox" class="form-check-input chk-gvpb-sv" data-group="${group.key}" data-mssv="${sv.mssv}" ${isChecked ? 'checked' : ''} ${disabledAttr}>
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
                const groupCbs = Array.from(tbody.querySelectorAll(`.chk-gvpb-sv[data-group="${CSS.escape(gKey)}"]`));
                const gHeaderCb = tbody.querySelector(`.chk-gvpb-group[data-group="${CSS.escape(gKey)}"]`);
                if (gHeaderCb) gHeaderCb.checked = groupCbs.every(item => item.checked);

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
                rows.push([stt++, g.displayName, sv.mssv, sv.hoTen, sv.lop, sv.deTai, sv.gvhd]);
            });
        });

        const ws = XLSX.utils.aoa_to_sheet(rows);
        ws['!cols'] = [{ wch: 6 }, { wch: 28 }, { wch: 15 }, { wch: 26 }, { wch: 12 }, { wch: 50 }, { wch: 26 }];
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, 'DS_SV_Theo_GVPB');
        XLSX.writeFile(wb, 'Danh_Sach_SV_Theo_GVPB.xlsx');
    }

    /**
     * Xuất 3_Phieu_GVPB cho các SV đã chọn:
     * - 1 SV -> Tải thẳng file Phieu_GVPB_<MSSV>_<HoTen>.docx
     * - >= 2 SV -> Nén chung tất cả vào gốc 1 file Phieu_GVPB_Theo_Lua_Chon.zip
     */
    async function exportSelectedPhieuGvpb() {
        if (selectedMssvSet.size === 0) return;

        if (typeof config.generatePhieuGvpbBlob !== 'function') {
            alert('Chưa kết nối hàm tạo mẫu 3_Phieu_GVPB.docx trong main.js!');
            return;
        }

        const allStudents = currentGroupedData.flatMap(g => g.students);
        const selectedStudents = allStudents.filter(sv => selectedMssvSet.has(sv.mssv));
        const meta = config.getSessionMeta();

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
            // Nén chung tất cả vào 1 file .ZIP (đặt tên kèm tên GVPB để dễ tra cứu & in ấn)
            zip.file(`Phieu_GVPB_${safeGvpb}_${sv.mssv}_${safeName}.docx`, blob);
        }

        const selectedFilterKey = document.getElementById('filterGvpbSelect').value;
        const filterObj = currentGroupedData.find(g => g.key === selectedFilterKey);
        const zipSuffix = filterObj
            ? filterObj.displayName.replace(/[\\/:*?"<>|]/g, '_')
            : 'Tat_Ca_GVPB';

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
