/**
 * MODULE ĐỘC LẬP: XUẤT HỒ SƠ & BẢNG ĐIỂM THEO TỪNG HỘI ĐỒNG (CHIA FOLDER -> NÉN .ZIP)
 * - Không can thiệp vào excel-exporter.js và docx-exporter.js.
 * - Gọi trực tiếp buildExcelReportWorkbook() để xuất Bảng điểm 1 sheet cho Hội đồng.
 * - Nạp trực tiếp templates (bienBan, phieuHD) để render & ghép Word 2 tầng có ngắt trang.
 */
(function (global) {
    'use strict';

    let config = {
        getExportRows: () => [],
        getSessionMeta: () => ({}),
        buildReportWorkbook: null,
        getTemplates: () => ({})
    };

    let currentCouncils = [];
    let selectedCouncilKeys = new Set();

    function normalizeKey(str) {
        return String(str || '').normalize('NFC').toUpperCase().replace(/\s+/g, ' ').trim();
    }

    function sanitizeFileName(str) {
        return String(str || 'Hoi_Dong').replace(/[\\/:*?"<>|]/g, '_').replace(/\s+/g, '_').trim();
    }

    function escapeXml(str) {
        return String(str ?? '')
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;')
            .replace(/'/g, '&apos;');
    }

    function extractOnlyHoiDongNumber(rawSoHD) {
        const s = String(rawSoHD || '').trim();
        if (!s) return '';
        const m = s.match(/(?:hội\s*đồng|hoi\s*dong|hđ|hd)?\s*(?:số|so|#|:|-|\.)?\s*(\d+[a-zA-Z0-9\-]*)/i);
        return m && m[1] ? m[1].trim() : s;
    }

    function prependMarkerLineToDocxZip(zipInstance, markerText) {
        const docFile = zipInstance.file('word/document.xml');
        if (!docFile) return;

        const xmlContent = docFile.asText();
        const markerParagraphXml =
            `<w:p>` +
                `<w:pPr>` +
                    `<w:jc w:val="right"/>` +
                    `<w:spacing w:before="0" w:after="60" w:line="240" w:lineRule="auto"/>` +
                `</w:pPr>` +
                `<w:r>` +
                    `<w:rPr>` +
                        `<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>` +
                        `<w:i/>` +
                        `<w:color w:val="595959"/>` +
                        `<w:sz w:val="20"/>` +
                        `<w:szCs w:val="20"/>` +
                    `</w:rPr>` +
                    `<w:t xml:space="preserve">${escapeXml(markerText)}</w:t>` +
                `</w:r>` +
            `</w:p>`;

        const updatedXml = xmlContent.replace(/(<w:body[^>]*>)/i, `$1${markerParagraphXml}`);
        zipInstance.file('word/document.xml', updatedXml);
    }

    function mergePizZipsWithPageBreaks(zipList) {
        if (!zipList || zipList.length === 0) return null;
        if (zipList.length === 1) {
            return zipList[0].generate({
                type: 'blob',
                mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
            });
        }

        const baseZip = zipList[0];
        const parser = new DOMParser();
        const serializer = new XMLSerializer();

        const baseXml = parser.parseFromString(baseZip.file('word/document.xml').asText(), 'application/xml');
        const baseBody = baseXml.getElementsByTagName('w:body')[0];
        const wNs = baseBody.namespaceURI || 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
        const existingSectPr = Array.from(baseBody.childNodes).find(n => n.nodeName === 'w:sectPr');

        const createPageBreakP = () => {
            const p = baseXml.createElementNS(wNs, 'w:p');
            const r = baseXml.createElementNS(wNs, 'w:r');
            const br = baseXml.createElementNS(wNs, 'w:br');
            br.setAttribute('w:type', 'page');
            r.appendChild(br);
            p.appendChild(r);
            return p;
        };

        for (let i = 1; i < zipList.length; i++) {
            const nextXml = parser.parseFromString(zipList[i].file('word/document.xml').asText(), 'application/xml');
            const nextBody = nextXml.getElementsByTagName('w:body')[0];

            const pb = createPageBreakP();
            if (existingSectPr) baseBody.insertBefore(pb, existingSectPr);
            else baseBody.appendChild(pb);

            Array.from(nextBody.childNodes).forEach(node => {
                if (node.nodeName === 'w:sectPr') return;
                const imported = baseXml.importNode(node, true);
                if (existingSectPr) baseBody.insertBefore(imported, existingSectPr);
                else baseBody.appendChild(imported);
            });
        }

        baseZip.file('word/document.xml', serializer.serializeToString(baseXml));
        return baseZip.generate({
            type: 'blob',
            mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
        });
    }

    /**
     * Render & ghép 2 tầng độc lập (không sửa docx-exporter.js):
     * - Tầng 1 (từng SV): 1_BIEN_BAN -> 4a_ChuTich -> 4b_PhanBien -> 4c_ThuKy
     * - Tầng 2 (toàn HĐ): ghép tất cả SV của Hội đồng vào 1 file Word có ngắt trang
     */
    function buildMergedWordForCouncil(councilStudents) {
        const tpls = config.getTemplates() || {};
        if (!tpls.bienBan && !tpls.phieuHD) {
            throw new Error('Chưa nạp được mẫu Word (templates.bienBan / templates.phieuHD).');
        }

        const customParser = (tag) => {
            const cleanTag = tag.replace(/\s+/g, ' ').trim();
            return {
                get: (scope) => {
                    if (cleanTag === '.') return scope;
                    return scope[cleanTag] !== undefined ? scope[cleanTag] : '';
                }
            };
        };

        const allCouncilZips = [];

        councilStudents.forEach((data, idx) => {
            const hdNumOnly = extractOnlyHoiDongNumber(data.so_hd);
            const sttTrongHD = idx + 1;
            const topMarkerLine = `HĐ số ${hdNumOnly || data.so_hd || ''} - STT ${sttTrongHD}`;

            // Giữ đúng bộ biến chuẩn của docx-exporter.js, để trống Thời gian & Địa điểm
            const blankDateDots = '.... tháng .... năm 20....';
            const baseContext = {
                KHOA: data.khoa || '',
                SO_HOI_DONG: data.so_hd || '',
                STT_HOI_DONG: String(sttTrongHD),
                NGÀY__BẢO_VỆ: blankDateDots,
                NGÀY_BẢO_VỆ: blankDateDots,
                GIỜ: '.... giờ .....',
                ĐỊA_ĐIỂM: 'Phòng ............, cơ sở ..............................',
                Chủ_tịch: data.chu_tich || '',
                Phản_biện: data.phan_bien || '',
                Thư_ký: data.thu_ky || '',
                GVHD: data.gvhd || '',
                HỌ_VÀ_TÊN: data.ho_ten || '',
                MÃ_SỐ_SV: data.ma_sv || '',
                LỚP: data.lop || '',
                TÊN_ĐỀ_TÀI_ĐỒ_ÁN_TỐT_NGHIỆP: data.de_tai || '',
                'Ghi tên thành viên HĐ tại đây': ''
            };

            const renderToZip = (templateBinary, extraContext = {}) => {
                if (!templateBinary) return null;
                const doc = new window.docxtemplater(new PizZip(templateBinary), {
                    paragraphLoop: true,
                    linebreaks: true,
                    delimiters: { start: '{{', end: '}}' },
                    parser: customParser
                });
                doc.render({ ...baseContext, ...extraContext });
                const renderedZip = doc.getZip();
                prependMarkerLineToDocxZip(renderedZip, topMarkerLine);
                return renderedZip;
            };

            const svZips = [
                renderToZip(tpls.bienBan),
                renderToZip(tpls.phieuHD, { 'Ghi tên thành viên HĐ tại đây': data.chu_tich || '' }),
                renderToZip(tpls.phieuHD, { 'Ghi tên thành viên HĐ tại đây': data.phan_bien || '' }),
                renderToZip(tpls.phieuHD, { 'Ghi tên thành viên HĐ tại đây': data.thu_ky || '' })
            ].filter(Boolean);

            allCouncilZips.push(...svZips);
        });

        return mergePizZipsWithPageBreaks(allCouncilZips);
    }

    /**
     * Gọi thẳng buildExcelReportWorkbook() của excel-exporter.js với dữ liệu 1 Hội đồng
     * đã xóa trống Thời gian, Phòng, Cơ sở & Điểm để tự động gom vào 1 sheet duy nhất.
     */
    async function buildBlankScoreExcelForCouncil(councilStudents, meta) {
        if (typeof config.buildReportWorkbook !== 'function') {
            throw new Error('Chưa truyền hàm buildExcelReportWorkbook vào HoidongBundleExportModule.');
        }

        // Tự động tìm giá trị ô input trên trang theo ID hoặc theo nhãn (label/placeholder) gần nhất
        const findInputValueByHints = (idList, labelRegex) => {
            for (const id of idList) {
                const el = document.getElementById(id);
                if (el && String(el.value || '').trim()) return String(el.value).trim();
            }
            const inputs = Array.from(document.querySelectorAll('input:not([type="hidden"]):not([type="file"]):not([type="checkbox"]):not([type="radio"]), select'));
            for (const inp of inputs) {
                const val = String(inp.value || '').trim();
                if (!val) continue;
                const container = inp.closest('.col, [class*="col-"], .form-group, .mb-2, .mb-3, .input-group, div') || inp.parentElement;
                const labelText = [
                    inp.getAttribute('placeholder') || '',
                    inp.getAttribute('aria-label') || '',
                    inp.name || '',
                    inp.id || '',
                    container?.querySelector('label, .input-group-text, small, span, strong')?.textContent || ''
                ].join(' ');
                if (labelRegex.test(labelText)) return val;
            }
            return '';
        };

        // Tách chuỗi ngày (yyyy-mm-dd hoặc dd-mm-yyyy) và ghép lại chuẩn dd/mm/yyyy
        const formatToVnDate = (raw) => {
            const s = String(raw ?? '').trim();
            if (!s) return '';
            const isoMatch = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:\b|T|\s)/);
            if (isoMatch) {
                const [, yyyy, mm, dd] = isoMatch;
                return `${dd.padStart(2, '0')}/${mm.padStart(2, '0')}/${yyyy}`;
            }
            const vnMatch = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/);
            if (vnMatch) {
                const [, dd, mm, yyyy] = vnMatch;
                return `${dd.padStart(2, '0')}/${mm.padStart(2, '0')}/${yyyy}`;
            }
            return s;
        };

        // Lấy danh sách Ngành từ dropdown chọn ngành hoặc từ thuộc tính nganh của SV trong Hội đồng
        const checkedNganhs = Array.from(document.querySelectorAll('#nganhDropdownMenu input[type="checkbox"]:checked'))
            .map(cb => cb.value || cb.parentElement?.textContent?.trim())
            .filter(Boolean);
        const svNganhs = Array.from(new Set(
            councilStudents.map(s => String(s.nganh || '').trim()).filter(Boolean)
        ));
        const resolvedNganh = (meta && meta.nganh)
            || (checkedNganhs.length > 0 ? checkedNganhs.join('\n') : svNganhs.join('\n'));

        const firstSv = councilStudents[0] || {};
        const rawNgayKy = (meta && (meta.ngayKyQD || meta.ngayKy))
            || firstSv.ngay_ky || firstSv.ngayKyQD
            || findInputValueByHints(['ngayKyInput', 'ngayKyQdInput', 'inputNgayKyQD', 'ngay-ky-input'], /ngày\s*ký/i);

        const resolvedMeta = {
            ...meta,
            nganh: resolvedNganh,
            dotThang: (meta && (meta.dotThang || meta.dot))
                || firstSv.dotThang || firstSv.dot
                || findInputValueByHints(['dotInput', 'dotThangInput', 'inputDot', 'dot-input'], /đợt|tháng/i),
            namCham: (meta && (meta.namCham || meta.nam))
                || firstSv.namCham || firstSv.nam
                || findInputValueByHints(['namInput', 'namChamInput', 'inputNam', 'nam-input'], /năm/i),
            soQD: (meta && meta.soQD)
                || firstSv.so_qd || firstSv.soQD
                || findInputValueByHints(['soQdInput', 'inputSoQD', 'soQDInput', 'so-qd-input'], /số\s*qđ|quyết\s*định/i),
            ngayKyQD: formatToVnDate(rawNgayKy)
        };

        const cleanedData = councilStudents.map(item => ({
            ...item,
            ngay: '',
            gio: '',
            phong: '',
            dia_diem: '',
            diem_gvhd: '',
            diem_ct: '',
            diem_pb: '',
            diem_tk: '',
            diem_chu: ''
        }));

        const wb = await config.buildReportWorkbook(cleanedData, resolvedMeta);
        if (wb.worksheets.length > 0) {
            const ws = wb.worksheets[0];
            const cleanSheetName = String(councilStudents[0]?.so_hd || 'Bang_Diem_HD')
                .replace(/[\\/*?:[\]]/g, '_')
                .substring(0, 30);
            ws.name = cleanSheetName || 'Bang_Diem_HD';

            // Căn chỉnh lại chiều cao các dòng header (dòng 3, 4, 5) để không bị cắt chữ khi in/xem
            [3, 4, 5].forEach(r => {
                if (!ws.getRow(r).height || ws.getRow(r).height < 20) {
                    ws.getRow(r).height = 20;
                }
            });
        }
        return await wb.xlsx.writeBuffer();
    }

    /**
     * Gom nhóm dữ liệu từ collectExportData() theo từng Hội đồng (cùng Tên/Số HĐ)
     */
    function collectGroupedCouncils() {
        const rows = config.getExportRows() || [];
        const councilMap = new Map();

        rows.forEach((item, idx) => {
            if (item.isEmptyHD || (!item.ma_sv && !item.ho_ten)) return;

            const rawSoHd = String(item.so_hd || `Hội đồng ${idx + 1}`).trim();
            const hdKey = normalizeKey(rawSoHd);

            if (!councilMap.has(hdKey)) {
                councilMap.set(hdKey, {
                    key: hdKey,
                    soHD: rawSoHd,
                    chuTich: item.chu_tich || '',
                    phanBien: item.phan_bien || '',
                    thuKy: item.thu_ky || '',
                    students: []
                });
            } else {
                const grp = councilMap.get(hdKey);
                if (!grp.chuTich && item.chu_tich) grp.chuTich = item.chu_tich;
                if (!grp.phanBien && item.phan_bien) grp.phanBien = item.phan_bien;
                if (!grp.thuKy && item.thu_ky) grp.thuKy = item.thu_ky;
            }

            const grp = councilMap.get(hdKey);
            if (!grp.students.some(s => s.ma_sv === item.ma_sv)) {
                grp.students.push(item);
            }
        });

        return Array.from(councilMap.values()).filter(hd => hd.students.length > 0);
    }

    function injectModalAndButton() {
        const existingBtn = document.getElementById('btnOpenHoidongBundleModal');
        if (existingBtn && !existingBtn.dataset.bound) {
            existingBtn.dataset.bound = '1';
            existingBtn.addEventListener('click', openModal);
        }

        if (!document.getElementById('modalHoidongBundleExport')) {
            const modalHtml = `
            <div class="modal fade" id="modalHoidongBundleExport" tabindex="-1" aria-hidden="true">
                <div class="modal-dialog modal-xl modal-dialog-centered modal-dialog-scrollable">
                    <div class="modal-content border-0 shadow-lg">
                        <div class="modal-header bg-dark text-white py-2">
                            <h6 class="modal-title fw-bold">🏛️ XUẤT HỒ SƠ & BẢNG ĐIỂM THEO HỘI ĐỒNG (CHIA THƯ MỤC TỪNG HỘI ĐỒNG)</h6>
                            <button type="button" class="btn-close btn-close-white" data-bs-dismiss="modal" aria-label="Đóng"></button>
                        </div>
                        <div class="modal-body p-3 bg-light">
                            <div class="alert alert-info py-2 px-3 mb-2 small border">
                                <strong>📦 Cấu trúc mỗi thư mục Hội đồng trong file .ZIP:</strong>
                                <ul class="mb-0 mt-1 ps-3">
                                    <li><strong>File Word gộp 2 tầng (ngắt trang từng phiếu):</strong> Mỗi SV gồm 4 phiếu (<code>1_BIEN_BAN</code> → <code>4a_Chủ tịch</code> → <code>4b_Phản biện</code> → <code>4c_Thư ký</code>), nối liền tất cả SV của Hội đồng.</li>
                                    <li><strong>File Excel Bảng điểm Hội đồng (1 sheet duy nhất):</strong> Gom toàn bộ SV của Hội đồng vào 1 sheet chuẩn, <strong>để trống Thời gian, Địa điểm và các cột điểm</strong>.</li>
                                </ul>
                            </div>

                            <div id="hdBundleAlert" class="alert alert-warning d-none py-2 px-3 mb-2 small"></div>

                            <div class="row g-2 align-items-end bg-white p-2 rounded border shadow-sm mb-2">
                                <div class="col-md-5">
                                    <label class="form-label small fw-bold text-muted mb-1">Lọc theo Hội đồng:</label>
                                    <select id="filterHdBundleSelect" class="form-select form-select-sm fw-bold">
                                        <option value="__ALL__">-- Tất cả Hội đồng --</option>
                                    </select>
                                </div>
                                <div class="col-md-4">
                                    <label class="form-label small fw-bold text-muted mb-1">Tìm nhanh (Số HĐ, Thành viên, Tên SV):</label>
                                    <input type="text" id="searchHdBundleInput" class="form-control form-control-sm" placeholder="Nhập từ khóa...">
                                </div>
                                <div class="col-md-3 text-md-end">
                                    <button type="button" id="btnExportSelectedHoidongBundles" class="btn btn-primary btn-sm fw-bold w-100" disabled>
                                        📦 Xuất .ZIP (<span id="countSelectedHdBundles">0</span> Hội đồng)
                                    </button>
                                </div>
                            </div>

                            <div class="d-flex justify-content-between align-items-center bg-white px-3 py-1 rounded border mb-2 small">
                                <div class="form-check mb-0">
                                    <input class="form-check-input" type="checkbox" id="chkSelectAllHdBundles">
                                    <label class="form-check-label fw-bold text-primary" for="chkSelectAllHdBundles">
                                        Chọn tất cả Hội đồng đang hiển thị
                                    </label>
                                </div>
                                <div class="text-muted">
                                    Đã chọn: <strong id="lblSelectedHdSummary" class="text-primary">0</strong> Hội đồng
                                </div>
                            </div>

                            <div class="table-responsive bg-white rounded border shadow-sm" style="max-height: 48vh;">
                                <table class="table table-bordered table-hover table-sm align-middle mb-0 small">
                                    <thead class="table-dark sticky-top">
                                        <tr>
                                            <th class="text-center" style="width: 42px;">Chọn</th>
                                            <th style="width: 140px;">Hội đồng</th>
                                            <th style="width: 240px;">Thành viên (CT / PB / TK)</th>
                                            <th class="text-center" style="width: 75px;">Số SV</th>
                                            <th>Danh sách Sinh viên thuộc Hội đồng</th>
                                        </tr>
                                    </thead>
                                    <tbody id="tbodyHdBundles"></tbody>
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
        hookMainZipButton();
    }

    function bindEvents() {
        const filterSel = document.getElementById('filterHdBundleSelect');
        if (!filterSel || filterSel.dataset.bound) return;
        filterSel.dataset.bound = '1';

        filterSel.addEventListener('change', renderTable);
        document.getElementById('searchHdBundleInput').addEventListener('input', renderTable);

        document.getElementById('chkSelectAllHdBundles').addEventListener('change', function () {
            const checked = this.checked;
            document.querySelectorAll('#tbodyHdBundles .chk-hd-bundle').forEach(cb => {
                cb.checked = checked;
                if (checked) selectedCouncilKeys.add(cb.dataset.key);
                else selectedCouncilKeys.delete(cb.dataset.key);
            });
            updateCounters();
        });

        document.getElementById('btnExportSelectedHoidongBundles').addEventListener('click', exportSelectedBundles);
    }

    function openModal() {
        const modal = bootstrap.Modal.getOrCreateInstance(document.getElementById('modalHoidongBundleExport'));
        modal.show();

        const alertEl = document.getElementById('hdBundleAlert');
        alertEl.classList.add('d-none');

        currentCouncils = collectGroupedCouncils();
        selectedCouncilKeys.clear();

        const filterSel = document.getElementById('filterHdBundleSelect');
        filterSel.innerHTML = `<option value="__ALL__">-- Tất cả Hội đồng (${currentCouncils.length} HĐ) --</option>` +
            currentCouncils.map(hd => `<option value="${hd.key}">${hd.soHD} (${hd.students.length} SV)</option>`).join('');

        if (currentCouncils.length === 0) {
            alertEl.innerHTML = '⚠️ Chưa có Hội đồng nào có Sinh viên. Vui lòng nạp dữ liệu hoặc xếp Sinh viên vào Hội đồng trước khi xuất.';
            alertEl.classList.remove('d-none');
        } else {
            currentCouncils.forEach(hd => selectedCouncilKeys.add(hd.key));
        }

        renderTable();
    }

    function renderTable() {
        const tbody = document.getElementById('tbodyHdBundles');
        const filterKey = document.getElementById('filterHdBundleSelect').value;
        const kw = normalizeKey(document.getElementById('searchHdBundleInput').value);

        const filtered = currentCouncils.filter(hd => {
            if (filterKey !== '__ALL__' && hd.key !== filterKey) return false;
            if (kw) {
                const svText = hd.students.map(s => `${s.ma_sv} ${s.ho_ten}`).join(' ');
                const hit = normalizeKey(`${hd.soHD} ${hd.chuTich} ${hd.phanBien} ${hd.thuKy} ${svText}`).includes(kw);
                if (!hit) return false;
            }
            return true;
        });

        if (filtered.length === 0) {
            tbody.innerHTML = `<tr><td colspan="5" class="text-center text-muted py-4">Không có Hội đồng nào phù hợp.</td></tr>`;
            updateCounters();
            return;
        }

        tbody.innerHTML = filtered.map(hd => {
            const checked = selectedCouncilKeys.has(hd.key) ? 'checked' : '';
            const svSummary = hd.students.map((s, i) => `${i + 1}. ${s.ho_ten} (${s.ma_sv})`).join(' • ');
            return `
                <tr>
                    <td class="text-center">
                        <input type="checkbox" class="form-check-input chk-hd-bundle" data-key="${hd.key}" ${checked}>
                    </td>
                    <td class="fw-bold text-primary">${hd.soHD}</td>
                    <td>
                        <div><strong>CT:</strong> ${hd.chuTich || '—'}</div>
                        <div><strong>PB:</strong> ${hd.phanBien || '—'}</div>
                        <div><strong>TK:</strong> ${hd.thuKy || '—'}</div>
                    </td>
                    <td class="text-center"><span class="badge bg-dark">${hd.students.length} SV</span></td>
                    <td class="small text-muted">${svSummary}</td>
                </tr>`;
        }).join('');

        tbody.querySelectorAll('.chk-hd-bundle').forEach(cb => {
            cb.addEventListener('change', function () {
                if (this.checked) selectedCouncilKeys.add(this.dataset.key);
                else selectedCouncilKeys.delete(this.dataset.key);
                updateCounters();
            });
        });

        updateCounters();
    }

    function updateCounters() {
        const cnt = selectedCouncilKeys.size;
        document.getElementById('countSelectedHdBundles').textContent = cnt;
        document.getElementById('lblSelectedHdSummary').textContent = cnt;
        document.getElementById('btnExportSelectedHoidongBundles').disabled = (cnt === 0);

        const visibleCbs = Array.from(document.querySelectorAll('#tbodyHdBundles .chk-hd-bundle'));
        const chkAll = document.getElementById('chkSelectAllHdBundles');
        chkAll.checked = visibleCbs.length > 0 && visibleCbs.every(cb => cb.checked);
    }

    async function exportSelectedBundles() {
        if (selectedCouncilKeys.size === 0) return;

        const btn = document.getElementById('btnExportSelectedHoidongBundles');
        const oldHtml = btn.innerHTML;
        btn.disabled = true;
        btn.innerHTML = '⏳ Đang tạo hồ sơ & nén .ZIP...';

        try {
            const chosenCouncils = currentCouncils.filter(hd => selectedCouncilKeys.has(hd.key));
            const meta = config.getSessionMeta();
            const zip = new JSZip();

            for (const council of chosenCouncils) {
                const folderName = sanitizeFileName(council.soHD);
                const folder = zip.folder(folderName);

                const mergedWordBlob = buildMergedWordForCouncil(council.students);
                if (mergedWordBlob) {
                    folder.file(`TongHop_BienBan_Va_PhieuCham_HoiDong_${folderName}.docx`, mergedWordBlob);
                }

                const blankExcelBuf = await buildBlankScoreExcelForCouncil(council.students, meta);
                folder.file(`Bang_Diem_${folderName}.xlsx`, blankExcelBuf);
            }

            const zipName = chosenCouncils.length === 1
                ? `Ho_So_${sanitizeFileName(chosenCouncils[0].soHD)}.zip`
                : `Ho_So_Theo_Hoi_Dong_${chosenCouncils.length}_HD.zip`;

            const zipBlob = await zip.generateAsync({ type: 'blob' });
            saveAs(zipBlob, zipName);
        } catch (err) {
            alert(`⛔ Lỗi xuất hồ sơ theo Hội đồng: ${err.message}`);
            console.error(err);
        } finally {
            btn.innerHTML = oldHtml;
            updateCounters();
        }
    }

    function sanitizeDocxExporterFolderName(name, fallback = 'Hoi_Dong') {
        const cleaned = String(name || '')
            .replace(/[\\/:*?"<>|]/g, '-')
            .replace(/\s+/g, ' ')
            .trim();
        return cleaned || fallback;
    }

    /**
     * Tự động chèn thêm file Word gộp & file Excel Bảng điểm của từng Hội đồng
     * vào thẳng bên trong thư mục Hội đồng của file Ho_So_Hoi_Dong_DATN.zip
     * khi người dùng bấm nút gốc "📦 Xuất Hồ sơ HĐ (.ZIP)" (không cần sửa docx-exporter.js).
     */
    function hookMainZipButton() {
        const attachInterceptor = () => {
            const mainZipBtn = Array.from(document.querySelectorAll('button')).find(
                b => b.id !== 'btnOpenHoidongBundleModal' && /Xuất Hồ sơ HĐ/i.test(b.textContent || '')
            );
            if (!mainZipBtn || mainZipBtn.dataset.hdBundleHooked === '1') return Boolean(mainZipBtn);
            mainZipBtn.dataset.hdBundleHooked = '1';

            // Dùng capture phase (true) để bọc window.saveAs ngay trước khi sự kiện click gốc chạy
            mainZipBtn.addEventListener('click', () => {
                if (typeof window.saveAs !== 'function' || window.saveAs.__isHdWrapped) return;

                const originalSaveAs = window.saveAs;
                const wrappedSaveAs = async function (blob, filename, ...rest) {
                    // Khôi phục lại saveAs gốc ngay lập tức để không ảnh hưởng các nút khác
                    window.saveAs = originalSaveAs;

                    if (blob instanceof Blob && /Ho_So_Hoi_Dong_DATN\.zip/i.test(String(filename || ''))) {
                        try {
                            const councils = collectGroupedCouncils();
                            if (councils.length > 0) {
                                const zip = await JSZip.loadAsync(blob);
                                const meta = config.getSessionMeta();

                                for (const council of councils) {
                                    // Dùng đúng quy tắc đặt tên thư mục của docx-exporter.js để gộp chung folder
                                    const hdFolderName = sanitizeDocxExporterFolderName(council.soHD, 'Hoi_Dong');
                                    const safeFileSuffix = sanitizeFileName(council.soHD);
                                    const folder = zip.folder(hdFolderName);

                                    const mergedWordBlob = buildMergedWordForCouncil(council.students);
                                    if (mergedWordBlob) {
                                        folder.file(`TongHop_BienBan_Va_PhieuCham_HoiDong_${safeFileSuffix}.docx`, mergedWordBlob);
                                    }

                                    const blankExcelBuf = await buildBlankScoreExcelForCouncil(council.students, meta);
                                    folder.file(`Bang_Diem_${safeFileSuffix}.xlsx`, blankExcelBuf);
                                }

                                const enrichedBlob = await zip.generateAsync({ type: 'blob' });
                                return originalSaveAs.call(this, enrichedBlob, filename, ...rest);
                            }
                        } catch (err) {
                            console.error('⚠️ Lỗi tự động nhúng hồ sơ tổng hợp theo Hội đồng vào ZIP:', err);
                        }
                    }

                    return originalSaveAs.call(this, blob, filename, ...rest);
                };

                wrappedSaveAs.__isHdWrapped = true;
                window.saveAs = wrappedSaveAs;

                // Tự động hoàn nguyên saveAs sau 15 giây nếu tiến trình xuất gốc bị hủy giữa chừng
                setTimeout(() => {
                    if (window.saveAs === wrappedSaveAs) {
                        window.saveAs = originalSaveAs;
                    }
                }, 15000);
            }, true);

            return true;
        };

        if (!attachInterceptor()) {
            const obs = new MutationObserver(() => {
                if (attachInterceptor()) obs.disconnect();
            });
            obs.observe(document.body, { childList: true, subtree: true });
            setTimeout(() => obs.disconnect(), 5000);
        }
    }
    
    global.HoidongBundleExportModule = {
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
