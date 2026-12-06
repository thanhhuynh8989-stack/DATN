/**
 * MODULE ĐỘC LẬP: XUẤT DS SINH VIÊN THEO GVHD & XUẤT HÀNG LOẠT PHIẾU GVHD (.DOCX / .ZIP)
 * - Không làm thay đổi state hay luồng xử lý hiện có của hệ thống.
 * - Nguyên tắc rà soát: Dữ liệu đã upload -> Fallback sang sample_files/DANH_SACH_SV_TOAN_TRUONG.xlsx
 * - Báo lỗi rõ ràng và đề nghị upload DS SV nếu file toàn trường không có cột GV HƯỚNG DẪN.
 */
(function (global) {
    'use strict';

    const DEFAULT_MASTER_PATH = 'sample_files/DANH_SACH_SV_TOAN_TRUONG.xlsx';

    let config = {
        masterFilePath: DEFAULT_MASTER_PATH,
        // Các hàm bridge lấy từ hệ thống hiện có (truyền vào khi init)
        getUploadedStudents: () => [],
        getSelectedKhoa: () => '',
        getSelectedNganhs: () => [],
        normalizeLecturerName: (name) => defaultNormalizeLecturer(name),
        cleanTempLecturerCode: (code) => (String(code || '').startsWith('TMP_') ? '' : code),
        generatePhieuGvhdBlob: null, // Hàm async (sv, meta) => Blob (.docx) sẵn có của hệ thống
        getSessionMeta: () => ({})
    };

    let cachedMasterStudents = null;
    let currentGroupedData = [];
    let selectedMssvSet = new Set();

    // Hàm fallback chuẩn hóa tên GV nếu chưa truyền hàm gốc vào
    function defaultNormalizeLecturer(name) {
        let s = String(name || '')
            .normalize('NFC')
            .replace(/\s+/g, ' ')
            .trim()
            .toLowerCase()
            .replace(/oà/g, 'òa').replace(/oá/g, 'óa').replace(/oả/g, 'ỏa').replace(/oã/g, 'õa').replace(/oạ/g, 'ọa')
            .replace(/uỳ/g, 'ùy').replace(/uý/g, 'úy').replace(/uỷ/g, 'ủy').replace(/uỹ/g, 'ũy').replace(/uỵ/g, 'ụy');

        // Xóa lặp toàn bộ tiền tố học hàm/học vị (kể cả viết dính "ts.nguyễn" hay sai dấu "th.s")
        const titleRegex = /^(giáo\s*sư|phó\s*giáo\s*sư|tiến\s*sĩ|thạc\s*sĩ|g\.?s|p\.?g\.?s|t\.?s|th\.?s|n\.?c\.?s|b\.?s|c\.?k\.?i{1,2}|k\.?s|c\.?n|g\.?v)[\s.\-\/]+/i;
        while (titleRegex.test(s)) {
            s = s.replace(titleRegex, '').trim();
        }

        // Chuẩn hóa khoảng trắng quanh ký hiệu phân biệt (A), (B)
        return s.replace(/\s*\(\s*/g, ' (').replace(/\s*\)\s*/g, ')').trim();
    }

    // Chuẩn hóa hình thức hiển thị tên Giảng viên đẹp & đồng nhất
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

    // Tách Tên chính (chữ cuối cùng không tính trong ngoặc) để sắp xếp chuẩn ABC tiếng Việt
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

    function normalizeHeader(str) {
        return String(str || '')
            .normalize('NFC')
            .toUpperCase()
            .replace(/\s+/g, ' ')
            .trim();
    }

    /**
     * Đọc & chuẩn hóa file DANH_SACH_SV_TOAN_TRUONG.xlsx
     * Xử lý chính xác trường hợp cột HỌ VÀ TÊN bị merge 2 cột C & D
     */
    async function loadAndValidateMasterFile() {
        if (cachedMasterStudents) return cachedMasterStudents;

        const res = await fetch(config.masterFilePath);
        if (!res.ok) {
            throw new Error(`Không tìm thấy file dữ liệu gốc (${config.masterFilePath}). Vui lòng upload Danh sách Sinh viên!`);
        }

        const buf = await res.arrayBuffer();
        const wb = XLSX.read(buf, { type: 'array' });
        const sheet = wb.Sheets[wb.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });

        // 1. Quét tìm dòng tiêu đề (chứa MSSV và HỌ VÀ TÊN)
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
                // Kiểm tra ô bên cạnh HỌ VÀ TÊN có trống (do merge cột C & D) hay không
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
            throw new Error('Cấu trúc file DANH_SACH_SV_TOAN_TRUONG không hợp lệ (không tìm thấy cột MSSV / HỌ VÀ TÊN).');
        }

        // 2. Kiểm tra bắt buộc cột GV HƯỚNG DẪN theo yêu cầu
        if (colMap.gvhd === -1) {
            throw new Error('MISSING_GVHD_COLUMN');
        }

        // 3. Trích xuất danh sách sinh viên
        const list = [];
        for (let r = headerRowIdx + 1; r < rows.length; r++) {
            const row = rows[r];
            const mssv = String(row[colMap.mssv] || '').trim();
            if (!mssv || !/\d/.test(mssv)) continue;

            const hoDem = String(row[colMap.hoTen] || '').trim();
            const ten = colMap.hoTenMerged ? String(row[colMap.hoTen + 1] || '').trim() : '';
            const hoTen = `${hoDem} ${ten}`.replace(/\s+/g, ' ').trim();

            const gvhd = String(row[colMap.gvhd] || '').trim();
            const lop = colMap.lop !== -1 ? String(row[colMap.lop] || '').trim() : '';
            const deTai = colMap.deTai !== -1 ? String(row[colMap.deTai] || '').trim() : '';
            const khoa = colMap.khoa !== -1 ? String(row[colMap.khoa] || '').trim() : '';

            list.push({
                mssv,
                hoTen,
                lop,
                deTai,
                gvhd,
                khoa,
                source: 'MASTER_FILE'
            });
        }

        cachedMasterStudents = list;
        return list;
    }

    /**
     * Nguyên tắc lựa chọn nguồn dữ liệu:
     * Ưu tiên 1: Các file đã được upload trong phiên hiện tại.
     * Ưu tiên 2: Nếu chưa upload -> Rà soát DANH_SACH_SV_TOAN_TRUONG.xlsx (báo lỗi nếu thiếu cột GVHD).
     */
    async function resolveStudentDataSource() {
        const uploaded = config.getUploadedStudents() || [];
        if (uploaded.length > 0) {
            return {
                sourceType: 'UPLOADED',
                students: uploaded.map(sv => ({
                    ...sv,
                    mssv: String(sv.mssv || sv.maSV || '').trim(),
                    hoTen: String(sv.hoTen || sv.tenSV || '').trim(),
                    lop: String(sv.lop || '').trim(),
                    deTai: String(sv.deTai || sv.tenDeTai || '').trim(),
                    gvhd: String(sv.gvhd || '').trim()
                }))
            };
        }

        // Fallback sang file toàn trường
        const masterList = await loadAndValidateMasterFile();
        const selectedKhoa = normalizeHeader(config.getSelectedKhoa());

        // Lọc theo Khoa đang chọn (nếu có) để danh sách gọn và đúng phạm vi
        const filtered = selectedKhoa
            ? masterList.filter(sv => !sv.khoa || selectedKhoa.includes(normalizeHeader(sv.khoa)) || normalizeHeader(sv.khoa).includes(selectedKhoa))
            : masterList;

        return {
            sourceType: 'MASTER',
            students: filtered.length > 0 ? filtered : masterList
        };
    }

    /**
     * Gom nhóm SV theo GVHD sử dụng phương án chuẩn hóa tên hiện có của hệ thống
     */
    function groupStudentsByLecturer(students) {
        const map = new Map();
        students.forEach(sv => {
            const rawGvhd = (sv.gvhd || '').trim();
            if (!rawGvhd) return;

            // Gom nhóm bằng bộ chuẩn hóa đa biến thể học vị
            const normKey = defaultNormalizeLecturer(rawGvhd);
            const formattedName = formatLecturerDisplayName(rawGvhd);

            if (!map.has(normKey)) {
                map.set(normKey, {
                    key: normKey,
                    displayName: formattedName,
                    students: []
                });
            } else {
                const existing = map.get(normKey);
                if (!/^(GS|PGS|TS|ThS)\./.test(existing.displayName) && /^(GS|PGS|TS|ThS)\./.test(formattedName)) {
                    existing.displayName = formattedName;
                }
            }
            map.get(normKey).students.push(sv);
        });

        // Sắp xếp bộ lọc và bảng theo Tên giảng viên (chữ cuối cùng không tính ngoặc)
        return Array.from(map.values()).sort((a, b) => compareVietnameseLecturers(a.displayName, b.displayName));
    }

    // =========================================================================
    // GIAO DIỆN MODAL & SỰ KIỆN TƯƠNG TÁC (TỰ ĐÓNG GÓI)
    // =========================================================================
    function mountTriggerButton() {
        if (document.getElementById('btnOpenGvhdExportModal')) return true;

        const existingExportBtn = Array.from(document.querySelectorAll('button')).find(
            b => /Xuất DS|Hồ sơ HĐ|Xuất Bảng/i.test(b.textContent || '')
        );
        const targetBar = existingExportBtn
            ? existingExportBtn.parentElement
            : document.querySelector('.action-bar, #bottomActionBar, .fixed-bottom');

        if (targetBar) {
            targetBar.insertAdjacentHTML('beforeend', `
                <button type="button" id="btnOpenGvhdExportModal" class="btn btn-outline-primary btn-sm fw-bold">
                    📋 DS SV & Phiếu GVHD
                </button>`);
            const btn = document.getElementById('btnOpenGvhdExportModal');
            if (btn) btn.addEventListener('click', openModal);
            return true;
        }
        return false;
    }

    function injectModalAndButton() {
        // 1. Gắn nút mở Modal vào thanh tác vụ
        if (!mountTriggerButton()) {
            const observer = new MutationObserver(() => {
                if (mountTriggerButton()) observer.disconnect();
            });
            observer.observe(document.body, { childList: true, subtree: true });
            setTimeout(() => observer.disconnect(), 2000);
        }

        // 2. Chèn đầy đủ HTML của Modal vào cuối trang trước khi gắn sự kiện
        if (!document.getElementById('modalGvhdExport')) {
            const modalHtml = `
            <div class="modal fade" id="modalGvhdExport" tabindex="-1" aria-hidden="true">
                <div class="modal-dialog modal-xl modal-dialog-centered modal-dialog-scrollable">
                    <div class="modal-content border-0 shadow-lg">
                        <div class="modal-header bg-primary text-white py-2">
                            <h6 class="modal-title fw-bold">📋 DANH SÁCH SINH VIÊN THEO GVHD & XUẤT PHIẾU GVHD</h6>
                            <button type="button" class="btn-close btn-close-white" data-bs-dismiss="modal" aria-label="Đóng"></button>
                        </div>
                        <div class="modal-body p-3 bg-light">
                            <div id="gvhdExportAlert" class="alert alert-warning d-none border-2 shadow-sm mb-3"></div>
                            <div id="gvhdExportWorkspace">
                                <div class="row g-2 align-items-center bg-white p-2 rounded border shadow-sm mb-2">
                                    <div class="col-md-4">
                                        <label class="form-label small fw-bold text-muted mb-1">Lọc theo Giảng viên Hướng dẫn:</label>
                                        <select id="filterGvhdSelect" class="form-select form-select-sm fw-bold">
                                            <option value="__ALL__">-- Tất cả Giảng viên Hướng dẫn --</option>
                                        </select>
                                    </div>
                                    <div class="col-md-4">
                                        <label class="form-label small fw-bold text-muted mb-1">Tìm nhanh (MSSV, Họ tên, Lớp, Đề tài):</label>
                                        <input type="text" id="searchGvhdSvInput" class="form-control form-control-sm" placeholder="Nhập từ khóa tìm kiếm...">
                                    </div>
                                    <div class="col-md-4 text-md-end">
                                        <div class="mb-1">
                                            <span id="badgeGvhdDataSource" class="badge bg-info text-dark">Đang tải dữ liệu...</span>
                                        </div>
                                        <div class="d-flex justify-content-md-end gap-1 flex-wrap">
                                            <button type="button" id="btnExportExcelByGvhd" class="btn btn-success btn-sm fw-bold">
                                                📊 Xuất Excel DS
                                            </button>
                                            <button type="button" id="btnExportSelectedPhieuGvhd" class="btn btn-danger btn-sm fw-bold" disabled>
                                                📄 Xuất Phiếu GVHD (<span id="countSelectedGvhdSv">0</span>)
                                            </button>
                                        </div>
                                    </div>
                                </div>
                                <div class="d-flex justify-content-between align-items-center bg-white px-3 py-2 rounded border mb-2 small">
                                    <div class="form-check mb-0">
                                        <input class="form-check-input" type="checkbox" id="chkSelectAllGvhdSv">
                                        <label class="form-check-label fw-bold text-primary" for="chkSelectAllGvhdSv">
                                            Chọn tất cả sinh viên đang hiển thị
                                        </label>
                                    </div>
                                    <div class="text-muted">
                                        Đã chọn: <strong id="lblSelectedSummary" class="text-danger">0</strong> sinh viên
                                    </div>
                                </div>
                                <div class="table-responsive bg-white rounded border shadow-sm" style="max-height: 52vh;">
                                    <table class="table table-bordered table-hover table-sm align-middle mb-0 small">
                                        <thead class="table-dark sticky-top">
                                            <tr>
                                                <th class="text-center" style="width: 42px;">Chọn</th>
                                                <th class="text-center" style="width: 48px;">STT</th>
                                                <th style="width: 115px;">MSSV</th>
                                                <th style="width: 190px;">Họ và tên</th>
                                                <th style="width: 95px;">Lớp</th>
                                                <th>Tên đề tài Đồ án Tốt nghiệp</th>
                                            </tr>
                                        </thead>
                                        <tbody id="tbodyGvhdStudents"></tbody>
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
        const btnOpen = document.getElementById('btnOpenGvhdExportModal');
        if (btnOpen) btnOpen.addEventListener('click', openModal);

        document.getElementById('filterGvhdSelect').addEventListener('change', renderTable);
        document.getElementById('searchGvhdSvInput').addEventListener('input', renderTable);

        // Tick chọn tất cả đang hiển thị
        document.getElementById('chkSelectAllGvhdSv').addEventListener('change', function () {
            const checked = this.checked;
            document.querySelectorAll('#tbodyGvhdStudents .chk-gvhd-sv').forEach(cb => {
                cb.checked = checked;
                const mssv = cb.dataset.mssv;
                if (checked) selectedMssvSet.add(mssv);
                else selectedMssvSet.delete(mssv);
            });
            document.querySelectorAll('#tbodyGvhdStudents .chk-gvhd-group').forEach(gcb => {
                gcb.checked = checked;
            });
            updateSelectionCounters();
        });

        // Xuất Excel DS theo GVHD
        document.getElementById('btnExportExcelByGvhd').addEventListener('click', exportExcelListByGvhd);

        // Xuất Phiếu GVHD cho các SV đã chọn
        document.getElementById('btnExportSelectedPhieuGvhd').addEventListener('click', exportSelectedPhieuGvhd);
    }

    async function openModal() {
        const modalEl = document.getElementById('modalGvhdExport');
        const modal = bootstrap.Modal.getOrCreateInstance(modalEl);
        const alertEl = document.getElementById('gvhdExportAlert');
        const workspaceEl = document.getElementById('gvhdExportWorkspace');

        alertEl.classList.add('d-none');
        workspaceEl.classList.remove('d-none');
        selectedMssvSet.clear();
        modal.show();

        try {
            const { sourceType, students } = await resolveStudentDataSource();
            currentGroupedData = groupStudentsByLecturer(students);

            const badge = document.getElementById('badgeGvhdDataSource');
            if (sourceType === 'UPLOADED') {
                badge.className = 'badge bg-success';
                badge.textContent = `🟢 Nguồn: File đã upload (${students.length} SV)`;
            } else {
                badge.className = 'badge bg-warning text-dark';
                badge.textContent = `🟡 Nguồn: DANH_SACH_SV_TOAN_TRUONG (${students.length} SV)`;
            }

            // Đổ danh sách GVHD vào dropdown lọc
            const selectEl = document.getElementById('filterGvhdSelect');
            selectEl.innerHTML = `<option value="__ALL__">-- Tất cả GVHD (${currentGroupedData.length} GV) --</option>` +
                currentGroupedData.map(g => `<option value="${g.key}">${g.displayName} (${g.students.length} SV)</option>`).join('');

            renderTable();
        } catch (err) {
            workspaceEl.classList.add('d-none');
            alertEl.classList.remove('d-none');
            if (err.message === 'MISSING_GVHD_COLUMN') {
                alertEl.innerHTML = `
                    <div class="fw-bold text-danger mb-1">⚠️ Không tìm thấy cột "GV HƯỚNG DẪN" trong dữ liệu sẵn có!</div>
                    <div>Bạn chưa upload file danh sách sinh viên và file <code>DANH_SACH_SV_TOAN_TRUONG.xlsx</code> hiện tại không có cột <strong>GV HƯỚNG DẪN</strong>. Vui lòng quay lại Bước 2 để <strong>upload file Danh sách Sinh viên (có cột GVHD)</strong> trước khi thực hiện chức năng này.</div>`;
            } else {
                alertEl.innerHTML = `<div class="fw-bold text-danger">⚠️ ${err.message}</div>`;
            }
        }
    }

    function getFilteredGroups() {
        const selectedGvhd = document.getElementById('filterGvhdSelect').value;
        const kw = normalizeHeader(document.getElementById('searchGvhdSvInput').value);

        return currentGroupedData
            .filter(g => selectedGvhd === '__ALL__' || g.key === selectedGvhd)
            .map(g => {
                const matchedSvs = kw
                    ? g.students.filter(sv =>
                        normalizeHeader(sv.mssv).includes(kw) ||
                        normalizeHeader(sv.hoTen).includes(kw) ||
                        normalizeHeader(sv.lop).includes(kw) ||
                        normalizeHeader(sv.deTai).includes(kw))
                    : g.students;
                return { ...g, students: matchedSvs };
            })
            .filter(g => g.students.length > 0);
    }

    function renderTable() {
        const tbody = document.getElementById('tbodyGvhdStudents');
        const groups = getFilteredGroups();

        if (groups.length === 0) {
            tbody.innerHTML = `<tr><td colspan="6" class="text-center text-muted py-4">Không tìm thấy sinh viên hoặc giảng viên hướng dẫn phù hợp.</td></tr>`;
            updateSelectionCounters();
            return;
        }

        let html = '';
        groups.forEach((group, gIdx) => {
            const allGroupChecked = group.students.every(sv => selectedMssvSet.has(sv.mssv));
            html += `
                <tr class="table-primary">
                    <td class="text-center">
                        <input type="checkbox" class="form-check-input chk-gvhd-group" data-group="${group.key}" ${allGroupChecked ? 'checked' : ''} title="Chọn tất cả SV của GVHD này">
                    </td>
                    <td colspan="5" class="fw-bold text-primary">
                        👨‍🏫 GVHD: ${group.displayName} <span class="badge bg-primary ms-1">${group.students.length} SV</span>
                    </td>
                </tr>`;

            group.students.forEach((sv, idx) => {
                const isChecked = selectedMssvSet.has(sv.mssv);
                html += `
                    <tr>
                        <td class="text-center">
                            <input type="checkbox" class="form-check-input chk-gvhd-sv" data-group="${group.key}" data-mssv="${sv.mssv}" ${isChecked ? 'checked' : ''}>
                        </td>
                        <td class="text-center">${idx + 1}</td>
                        <td class="fw-semibold">${sv.mssv}</td>
                        <td>${sv.hoTen}</td>
                        <td>${sv.lop}</td>
                        <td>${sv.deTai}</td>
                    </tr>`;
            });
        });

        tbody.innerHTML = html;

        // Gắn sự kiện cho checkbox từng nhóm GVHD
        tbody.querySelectorAll('.chk-gvhd-group').forEach(gcb => {
            gcb.addEventListener('change', function () {
                const gKey = this.dataset.group;
                const checked = this.checked;
                tbody.querySelectorAll(`.chk-gvhd-sv[data-group="${CSS.escape(gKey)}"]`).forEach(cb => {
                    cb.checked = checked;
                    if (checked) selectedMssvSet.add(cb.dataset.mssv);
                    else selectedMssvSet.delete(cb.dataset.mssv);
                });
                updateSelectionCounters();
            });
        });

        // Gắn sự kiện cho checkbox từng SV
        tbody.querySelectorAll('.chk-gvhd-sv').forEach(cb => {
            cb.addEventListener('change', function () {
                if (this.checked) selectedMssvSet.add(this.dataset.mssv);
                else selectedMssvSet.delete(this.dataset.mssv);

                const gKey = this.dataset.group;
                const groupCbs = Array.from(tbody.querySelectorAll(`.chk-gvhd-sv[data-group="${CSS.escape(gKey)}"]`));
                const gHeaderCb = tbody.querySelector(`.chk-gvhd-group[data-group="${CSS.escape(gKey)}"]`);
                if (gHeaderCb) gHeaderCb.checked = groupCbs.every(item => item.checked);

                updateSelectionCounters();
            });
        });

        updateSelectionCounters();
    }

    function updateSelectionCounters() {
        const count = selectedMssvSet.size;
        document.getElementById('countSelectedGvhdSv').textContent = count;
        document.getElementById('lblSelectedSummary').textContent = count;
        document.getElementById('btnExportSelectedPhieuGvhd').disabled = (count === 0);

        const visibleCbs = Array.from(document.querySelectorAll('#tbodyGvhdStudents .chk-gvhd-sv'));
        const chkAll = document.getElementById('chkSelectAllGvhdSv');
        chkAll.checked = visibleCbs.length > 0 && visibleCbs.every(cb => cb.checked);
    }

    /**
     * Xuất Excel danh sách SV phân nhóm theo GVHD
     */
    function exportExcelListByGvhd() {
        const groups = getFilteredGroups();
        const rows = [['STT', 'GV HƯỚNG DẪN', 'MSSV', 'HỌ VÀ TÊN', 'LỚP', 'TÊN ĐỀ TÀI ĐỒ ÁN TỐT NGHIỆP']];
        let stt = 1;
        groups.forEach(g => {
            g.students.forEach(sv => {
                rows.push([stt++, g.displayName, sv.mssv, sv.hoTen, sv.lop, sv.deTai]);
            });
        });

        const ws = XLSX.utils.aoa_to_sheet(rows);
        ws['!cols'] = [{ wch: 6 }, { wch: 28 }, { wch: 15 }, { wch: 26 }, { wch: 12 }, { wch: 55 }];
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, 'DS_SV_Theo_GVHD');
        XLSX.writeFile(wb, 'Danh_Sach_SV_Theo_GVHD.xlsx');
    }

    /**
     * Xuất Phieu_GVHD cho các SV được chọn:
     * - 1 SV -> Tải trực tiếp file Phieu_GVHD_<MSSV>_<HoTen>.docx
     * - >= 2 SV -> Đóng gói thành file Phieu_GVHD_Da_Chon.zip (chia thư mục theo từng GVHD)
     */
    async function exportSelectedPhieuGvhd() {
        if (selectedMssvSet.size === 0) return;

        if (typeof config.generatePhieuGvhdBlob !== 'function') {
            alert('Chưa kết nối hàm tạo mẫu Phieu_GVHD.docx từ hệ thống chính!');
            return;
        }

        const allStudents = currentGroupedData.flatMap(g => g.students);
        const selectedStudents = allStudents.filter(sv => selectedMssvSet.has(sv.mssv));
        const meta = config.getSessionMeta();

        if (selectedStudents.length === 1) {
            const sv = selectedStudents[0];
            const blob = await config.generatePhieuGvhdBlob(sv, meta);
            const safeName = sv.hoTen.replace(/[\\/:*?"<>|]/g, '_');
            triggerDownload(blob, `Phieu_GVHD_${sv.mssv}_${safeName}.docx`);
            return;
        }

        const zip = new JSZip();
        for (const sv of selectedStudents) {
            const blob = await config.generatePhieuGvhdBlob(sv, meta);
            const safeGvhd = (sv.gvhd || 'GVHD').replace(/[\\/:*?"<>|]/g, '_');
            const safeName = sv.hoTen.replace(/[\\/:*?"<>|]/g, '_');
            zip.folder(safeGvhd).file(`Phieu_GVHD_${sv.mssv}_${safeName}.docx`, blob);
        }

        const zipBlob = await zip.generateAsync({ type: 'blob' });
        triggerDownload(zipBlob, 'Phieu_GVHD_Theo_Lua_Chon.zip');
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

    // Public API
    global.GvhdExportModule = {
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
