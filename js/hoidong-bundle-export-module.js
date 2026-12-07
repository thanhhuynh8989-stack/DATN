/**
 * MODULE ĐỘC LẬP: XUẤT HỒ SƠ THEO HỘI ĐỒNG (CHIA FOLDER TỪNG HỘI ĐỒNG -> NÉN .ZIP)
 * Trong mỗi folder Hội đồng gồm:
 *  1. File Word tổng hợp ghép theo từng SV có ngắt trang:
 *     [SV 1: 1_BIEN_BAN_BAO_VE_DATN -> ngắt trang -> 4_Phieu_Hoi_Dong] -> ngắt trang -> [SV 2: ...]
 *  2. File Excel Bảng điểm của Hội đồng đó (cùng cấu trúc/công thức với file (5) Xuất Bảng điểm,
 *     để trống phần Thời gian, Phòng/Cơ sở và để trống các cột điểm).
 */
(function (global) {
    'use strict';

    const DEFAULT_MASTER_PATH = 'sample_files/DANH_SACH_SV_TOAN_TRUONG.xlsx';

    let config = {
        masterFilePath: DEFAULT_MASTER_PATH,
        getUploadedStudents: () => [],
        getSelectedKhoa: () => '',
        getSelectedNganhText: () => '',
        getSessionMeta: () => ({}),
        generateCustomCouncilScoreExcel: null // Tùy chọn: hook nếu muốn dùng hàm xuất bảng điểm gốc từ excel-exporter.js
    };

    let cachedMasterMap = null;
    let currentCouncils = [];
    let selectedCouncilKeys = new Set();

    function normalizeHeader(str) {
        return String(str || '').normalize('NFC').toUpperCase().replace(/\s+/g, ' ').trim();
    }

    function sanitizeFileName(str) {
        return String(str || 'Hoi_Dong').replace(/[\\/:*?"<>|]/g, '_').replace(/\s+/g, '_').trim();
    }

    async function getMasterSchoolMap() {
        if (cachedMasterMap) return cachedMasterMap;
        try {
            const res = await fetch(config.masterFilePath);
            if (!res.ok) return new Map();
            const buf = await res.arrayBuffer();
            const wb = XLSX.read(buf, { type: 'array' });
            const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: '' });

            let hIdx = -1;
            let col = { mssv: -1, hoTen: -1, merged: false, lop: -1, deTai: -1, gvhd: -1, khoa: -1 };
            for (let r = 0; r < Math.min(rows.length, 15); r++) {
                const row = rows[r].map(normalizeHeader);
                const iM = row.findIndex(c => c === 'MSSV' || c === 'MÃ SV' || c === 'MÃ SỐ SV');
                const iH = row.findIndex(c => c.includes('HỌ VÀ TÊN') || c.includes('HỌ TÊN'));
                if (iM !== -1 && iH !== -1) {
                    hIdx = r;
                    col.mssv = iM;
                    col.hoTen = iH;
                    col.merged = (iH + 1 < row.length && row[iH + 1] === '');
                    col.lop = row.findIndex(c => c === 'LỚP' || c.includes('MÃ LỚP'));
                    col.deTai = row.findIndex(c => c.includes('ĐỀ TÀI'));
                    col.gvhd = row.findIndex(c => c.includes('GV HƯỚNG DẪN') || c === 'GVHD');
                    col.khoa = row.findIndex(c => c === 'KHOA');
                    break;
                }
            }
            if (hIdx === -1) return new Map();

            const map = new Map();
            for (let r = hIdx + 1; r < rows.length; r++) {
                const row = rows[r];
                const mssv = String(row[col.mssv] || '').trim();
                if (!mssv || !/\d/.test(mssv)) continue;
                const hoTen = `${String(row[col.hoTen] || '').trim()} ${col.merged ? String(row[col.hoTen + 1] || '').trim() : ''}`.replace(/\s+/g, ' ').trim();
                map.set(mssv, {
                    mssv,
                    hoTen,
                    lop: col.lop !== -1 ? String(row[col.lop] || '').trim() : '',
                    deTai: col.deTai !== -1 ? String(row[col.deTai] || '').trim() : '',
                    gvhd: col.gvhd !== -1 ? String(row[col.gvhd] || '').trim() : '',
                    khoa: col.khoa !== -1 ? String(row[col.khoa] || '').trim() : ''
                });
            }
            cachedMasterMap = map;
            return map;
        } catch (e) {
            return new Map();
        }
    }

    /**
     * Quét tất cả khung Hội đồng đang có trên màn hình và gom nhóm các khung cùng Số/Tên Hội đồng
     */
    async function collectGroupedCouncilsFromDOM() {
        const uploadedPool = config.getUploadedStudents() || [];
        const uploadedMap = new Map(uploadedPool.map(s => [String(s.mssv || s.maSV || '').trim(), s]));
        const masterMap = await getMasterSchoolMap();

        const councilMap = new Map();
        const boxes = document.querySelectorAll('.box-hoidong');

        boxes.forEach((box, idx) => {
            // 1. Đọc đúng tên/số Hội đồng từ ô input đầu tiên trong header khung Hội đồng
            const headerInputs = Array.from(box.querySelectorAll('input[type="text"], input:not([type])'));
            const rawSoHd = (headerInputs[0]?.value || '').trim() || `Hội đồng ${idx + 1}`;
            const hdKey = normalizeHeader(rawSoHd);

            // 2. Đọc đúng Chủ tịch, Phản biện, Thư ký theo nhãn hàng chứa thẻ .card-item
            const getMemberByRowLabel = (regex) => {
                const rows = Array.from(box.querySelectorAll('.row, .d-flex, .mb-2, .mb-1, div'));
                for (const row of rows) {
                    // Chỉ xét các container trực tiếp chứa nhãn chức danh và thẻ giảng viên
                    if (row.children.length > 0 && row.children.length <= 4 && regex.test(row.textContent || '')) {
                        const card = row.querySelector('.card-item');
                        if (card) {
                            return (card.getAttribute('data-name') || card.querySelector('.fw-bold, strong')?.textContent || card.textContent || '')
                                .replace(/\(Mã:.*?\)/gi, '')
                                .replace(/✕/g, '')
                                .trim();
                        }
                    }
                }
                return '';
            };

            const chuTich = getMemberByRowLabel(/chủ tịch\s*:/i);
            const phanBien = getMemberByRowLabel(/phản biện\s*:/i);
            const thuKy = getMemberByRowLabel(/thư ký\s*:/i);

            if (!councilMap.has(hdKey)) {
                councilMap.set(hdKey, {
                    key: hdKey,
                    soHD: rawSoHd,
                    chuTich,
                    phanBien,
                    thuKy,
                    students: []
                });
            } else {
                const existing = councilMap.get(hdKey);
                if (!existing.chuTich && chuTich) existing.chuTich = chuTich;
                if (!existing.phanBien && phanBien) existing.phanBien = phanBien;
                if (!existing.thuKy && thuKy) existing.thuKy = thuKy;
            }

            const councilObj = councilMap.get(hdKey);
            const seenInHd = new Set(councilObj.students.map(s => s.mssv));

            box.querySelectorAll('.dropzone-sv .card-item').forEach(svEl => {
                const mssvAttr = svEl.getAttribute('data-id') || svEl.getAttribute('data-mssv') || '';
                const mssvMatch = mssvAttr || ((svEl.textContent || '').match(/\b\d{8,12}\b/) || [''])[0];
                const mssv = String(mssvMatch).trim();
                if (!mssv || seenInHd.has(mssv)) return;
                seenInHd.add(mssv);

                const up = uploadedMap.get(mssv) || {};
                const ms = masterMap.get(mssv) || {};

                councilObj.students.push({
                    mssv,
                    hoTen: (up.hoTen || up.hoTenSV || svEl.getAttribute('data-name') || ms.hoTen || '').trim(),
                    lop: (up.lop || svEl.getAttribute('data-lop') || ms.lop || '').trim(),
                    nganh: (up.nganh || ms.nganh || '').trim(),
                    deTai: (up.deTai || up.tenDeTai || svEl.getAttribute('data-detai') || ms.deTai || '').trim(),
                    gvhd: (up.gvhd || svEl.getAttribute('data-gvhd') || ms.gvhd || '').trim(),
                    chuTich: councilObj.chuTich,
                    phanBien: councilObj.phanBien,
                    thuKy: councilObj.thuKy,
                    hoiDong: rawSoHd
                });
            });
        });

        return Array.from(councilMap.values()).filter(hd => hd.students.length > 0);
    }

    // =========================================================================
    // 1. RENDER & GHÉP NHIỀU FILE DOCX CÓ NGẮT TRANG CHUẨN OOXML
    // =========================================================================
    async function getTemplateBuffer(customKey, fallbackPath) {
        if (typeof customScoringTemplates !== 'undefined' && customScoringTemplates[customKey]) {
            return customScoringTemplates[customKey];
        }
        if (typeof loadedTemplates !== 'undefined' && loadedTemplates[customKey]) {
            return loadedTemplates[customKey];
        }
        if (window.appTemplates && window.appTemplates[customKey]) {
            return window.appTemplates[customKey];
        }
        const res = await fetch(fallbackPath);
        if (!res.ok) throw new Error(`Không tìm thấy file mẫu ${fallbackPath}`);
        return await res.arrayBuffer();
    }

    function renderSingleDocxBuffer(templateBuffer, dataObj) {
        const zip = new PizZip(templateBuffer);
        const doc = new window.docxtemplater(zip, {
            paragraphLoop: true,
            linebreaks: true,
            delimiters: { start: '{{', end: '}}' },
            // Bắt buộc: biến nào trống/undefined sẽ trả về chuỗi rỗng "", không bao giờ in chữ "undefined"
            nullGetter: () => ''
        });
        doc.render(dataObj);
        return doc.getZip().generate({ type: 'arraybuffer' });
    }

    /**
     * Ghép tuần tự mảng các file .docx (ArrayBuffer) thành 1 file .docx duy nhất,
     * chèn ngắt trang chuẩn (<w:br w:type="page"/>) giữa mỗi phiếu.
     */
    function mergeDocxBuffersWithPageBreaks(docxBuffers) {
        if (!docxBuffers || docxBuffers.length === 0) return null;
        if (docxBuffers.length === 1) {
            return new Blob([docxBuffers[0]], {
                type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
            });
        }

        const baseZip = new PizZip(docxBuffers[0]);
        const parser = new DOMParser();
        const serializer = new XMLSerializer();

        const baseDocXmlStr = baseZip.file('word/document.xml').asText();
        const baseXml = parser.parseFromString(baseDocXmlStr, 'application/xml');
        const baseBody = baseXml.getElementsByTagName('w:body')[0];
        const wNs = baseBody.namespaceURI || 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

        // Giữ lại thẻ <w:sectPr> (cấu hình khổ giấy, lề trang) để luôn nằm ở cuối cùng của <w:body>
        const existingSectPr = Array.from(baseBody.childNodes).find(n => n.nodeName === 'w:sectPr');

        const createPageBreakParagraph = () => {
            const p = baseXml.createElementNS(wNs, 'w:p');
            const r = baseXml.createElementNS(wNs, 'w:r');
            const br = baseXml.createElementNS(wNs, 'w:br');
            br.setAttribute('w:type', 'page');
            r.appendChild(br);
            p.appendChild(r);
            return p;
        };

        for (let i = 1; i < docxBuffers.length; i++) {
            const nextZip = new PizZip(docxBuffers[i]);
            const nextDocXmlStr = nextZip.file('word/document.xml').asText();
            const nextXml = parser.parseFromString(nextDocXmlStr, 'application/xml');
            const nextBody = nextXml.getElementsByTagName('w:body')[0];

            // Chèn ngắt trang trước khi nối phiếu tiếp theo
            const pbNode = createPageBreakParagraph();
            if (existingSectPr) baseBody.insertBefore(pbNode, existingSectPr);
            else baseBody.appendChild(pbNode);

            // Copy toàn bộ nội dung (đoạn văn, bảng biểu) của phiếu tiếp theo (trừ w:sectPr)
            Array.from(nextBody.childNodes).forEach(node => {
                if (node.nodeName === 'w:sectPr') return;
                const imported = baseXml.importNode(node, true);
                if (existingSectPr) baseBody.insertBefore(imported, existingSectPr);
                else baseBody.appendChild(imported);
            });
        }

        const mergedXmlStr = serializer.serializeToString(baseXml);
        baseZip.file('word/document.xml', mergedXmlStr);

        return baseZip.generate({
            type: 'blob',
            mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
        });
    }

    /**
     * Tạo file Word tổng hợp cho 1 Hội đồng theo Cách A:
     * [SV 1: 1_BIEN_BAN_BAO_VE_DATN -> ngắt trang -> 4_Phieu_Hoi_Dong] -> ngắt trang -> [SV 2: ...]
     * Để trống thông tin Thời gian, Phòng, Cơ sở.
     */
    async function buildMergedCouncilWordBlob(council, meta) {
        const bienBanTpl = await getTemplateBuffer('bienBan', 'templates/1_BIEN_BAN_BAO_VE_DATN.docx');
        const phieuHdTpl = await getTemplateBuffer('phieuHoiDong', 'templates/4_Phieu_Hoi_Dong.docx');

        const khoaVal = meta.khoa || config.getSelectedKhoa() || '';
        const dotVal = meta.dot || document.getElementById('dotInput')?.value || '';
        const namVal = meta.nam || document.getElementById('namInput')?.value || '';
        const soQdVal = meta.soQD || document.getElementById('soQdInput')?.value || '';
        const ngayKyVal = meta.ngayKy || document.getElementById('ngayKyInput')?.value || '';

        const buffersToMerge = [];

        // Tách riêng số thứ tự HĐ (VD: "Hội Đồng 1" -> "1") phòng trường hợp mẫu ghi "Hội đồng số {{SỐ_HĐ}}"
            const soHdNumberOnly = (council.soHD || '').replace(/^hội\s*đồng\s*(số\s*)?/i, '').trim() || council.soHD;

            const payload = {
                KHOA: khoaVal,
                NGÀNH: sv.nganh || config.getSelectedNganhText() || '',
                ĐỢT: dotVal,
                NĂM: namVal,
                SỐ_QĐ: soQdVal,
                NGÀY_KÝ: ngayKyVal,
                // Đầy đủ biến thể Số / Tên Hội đồng
                HỘI_ĐỒNG: council.soHD || '',
                TÊN_HỘI_ĐỒNG: council.soHD || '',
                SỐ_HỘI_ĐỒNG: soHdNumberOnly,
                SỐ_HĐ: soHdNumberOnly,
                // Để trống toàn bộ Thời gian & Địa điểm theo yêu cầu
                NGÀY_BẢO_VỆ: '',
                NGÀY: '',
                GIỜ: '',
                GIỜ_BẢO_VỆ: '',
                BUỔI: '',
                THỜI_GIAN: '',
                PHÒNG: '',
                CƠ_SỞ: '',
                ĐỊA_ĐIỂM: '',
                // Đầy đủ biến thể Chủ tịch, Phản biện, Thư ký
                CHỦ_TỊCH: council.chuTich || '',
                CHỦ_TỊCH_HĐ: council.chuTich || '',
                CHỦ_TỊCH_HỘI_ĐỒNG: council.chuTich || '',
                PHẢN_BIỆN: council.phanBien || '',
                Phản_biện: council.phanBien || '',
                GVPB: council.phanBien || '',
                GIẢNG_VIÊN_PHẢN_BIỆN: council.phanBien || '',
                ỦY_VIÊN: council.phanBien || '',
                THƯ_KÝ: council.thuKy || '',
                THƯ_KÝ_HĐ: council.thuKy || '',
                THƯ_KÝ_HỘI_ĐỒNG: council.thuKy || '',
                // Thông tin Sinh viên & Đề tài
                HỌ_VÀ_TÊN: sv.hoTen || '',
                TÊN_SINH_VIÊN: sv.hoTen || '',
                MÃ_SỐ_SV: sv.mssv || '',
                MSSV: sv.mssv || '',
                LỚP: sv.lop || '',
                TÊN_ĐỀ_TÀI_ĐỒ_ÁN_TỐT_NGHIỆP: sv.deTai || '',
                TÊN_ĐỀ_TÀI: sv.deTai || '',
                GVHD: sv.gvhd || '',
                GIẢNG_VIÊN_HƯỚNG_DẪN: sv.gvhd || ''
            };

            // 1. Biên bản bảo vệ ĐATN của SV
            buffersToMerge.push(renderSingleDocxBuffer(bienBanTpl, payload));
            // 2. Phiếu chấm Hội đồng của SV
            buffersToMerge.push(renderSingleDocxBuffer(phieuHdTpl, payload));
        }

        return mergeDocxBuffersWithPageBreaks(buffersToMerge);
    }

    // =========================================================================
    // 2. XUẤT BẢNG ĐIỂM EXCEL CHO HỘI ĐỒNG (ĐỂ TRỐNG THỜI GIAN, ĐỊA ĐIỂM & ĐIỂM)
    // =========================================================================
    async function buildCouncilBlankScoreExcelBuffer(council, meta) {
        if (typeof config.generateCustomCouncilScoreExcel === 'function') {
            return await config.generateCustomCouncilScoreExcel(council, meta);
        }

        const wb = new ExcelJS.Workbook();
        const ws = wb.addWorksheet('Bang_Diem_HD', {
            pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 }
        });

        const khoaVal = (meta.khoa || config.getSelectedKhoa() || '').toUpperCase();
        const dotVal = meta.dot || document.getElementById('dotInput')?.value || '...';
        const namVal = meta.nam || document.getElementById('namInput')?.value || '...';
        const soQdVal = meta.soQD || document.getElementById('soQdInput')?.value || '......';
        const ngayKyVal = meta.ngayKy || document.getElementById('ngayKyInput')?.value || '.../.../20...';
        const nganhVal = config.getSelectedNganhText() || Array.from(new Set(council.students.map(s => s.nganh).filter(Boolean))).join(', ');

        // Tiêu đề trường & đơn vị
        ws.mergeCells('A1:D1');
        ws.getCell('A1').value = 'ĐẠI HỌC DUY TÂN';
        ws.getCell('A1').font = { name: 'Times New Roman', size: 11, bold: true };
        ws.getCell('A1').alignment = { horizontal: 'center' };

        ws.mergeCells('A2:D2');
        ws.getCell('A2').value = khoaVal ? `KHOA ${khoaVal}` : 'TRƯỜNG CÔNG NGHỆ & KỸ THUẬT';
        ws.getCell('A2').font = { name: 'Times New Roman', size: 11, bold: true };
        ws.getCell('A2').alignment = { horizontal: 'center' };

        ws.mergeCells('F1:M1');
        ws.getCell('F1').value = 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM';
        ws.getCell('F1').font = { name: 'Times New Roman', size: 11, bold: true };
        ws.getCell('F1').alignment = { horizontal: 'center' };

        ws.mergeCells('F2:M2');
        ws.getCell('F2').value = 'Độc lập - Tự do - Hạnh phúc';
        ws.getCell('F2').font = { name: 'Times New Roman', size: 11, bold: true, underline: true };
        ws.getCell('F2').alignment = { horizontal: 'center' };

        // Tên bảng điểm
        ws.mergeCells('A4:M4');
        ws.getCell('A4').value = `BẢNG TỔNG HỢP ĐIỂM ĐÁNH GIÁ ĐỒ ÁN TỐT NGHIỆP — ${council.soHD.toUpperCase()}`;
        ws.getCell('A4').font = { name: 'Times New Roman', size: 13, bold: true };
        ws.getCell('A4').alignment = { horizontal: 'center' };

        ws.mergeCells('A5:M5');
        ws.getCell('A5').value = `Đợt: ${dotVal} — Năm học: ${namVal} (Kèm theo Quyết định số: ${soQdVal} ngày ${ngayKyVal})`;
        ws.getCell('A5').font = { name: 'Times New Roman', size: 11, italic: true };
        ws.getCell('A5').alignment = { horizontal: 'center' };

        ws.mergeCells('A6:M6');
        ws.getCell('A6').value = `Ngành / Chuyên ngành: ${nganhVal}`;
        ws.getCell('A6').font = { name: 'Times New Roman', size: 11, bold: true };
        ws.getCell('A6').alignment = { horizontal: 'left' };

        // Dòng Thời gian & Địa điểm ĐỂ TRỐNG theo yêu cầu
        ws.mergeCells('A7:M7');
        ws.getCell('A7').value = 'Thời gian: ............................................................     Phòng: ......................     Cơ sở: ................................................';
        ws.getCell('A7').font = { name: 'Times New Roman', size: 11, italic: true };

        // Thành viên Hội đồng
        ws.mergeCells('A8:M8');
        ws.getCell('A8').value = `Chủ tịch HĐ: ${council.chuTich || '..............................'}   |   Phản biện: ${council.phanBien || '..............................'}   |   Thư ký: ${council.thuKy || '..............................'}`;
        ws.getCell('A8').font = { name: 'Times New Roman', size: 11, bold: true };

        // Header bảng điểm (Dòng 10-11)
        const headersRow1 = ['STT', 'MSSV', 'Họ và tên Sinh viên', 'Lớp', 'Tên đề tài Đồ án Tốt nghiệp', 'GV Hướng dẫn',
            'Điểm GVHD\n(30%)', 'Điểm Hội đồng chấm (70%)', '', '', 'TB HĐ\n(70%)', 'Điểm Tổng\n(Hệ 10)', 'Điểm bằng chữ'];
        const headersRow2 = ['', '', '', '', '', '', '', 'Chủ tịch', 'Phản biện', 'Thư ký', '', '', ''];

        ws.getRow(10).values = headersRow1;
        ws.getRow(11).values = headersRow2;

        ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'K', 'L', 'M'].forEach(col => {
            ws.mergeCells(`${col}10:${col}11`);
        });
        ws.mergeCells('H10:J10');

        [10, 11].forEach(rIdx => {
            const row = ws.getRow(rIdx);
            row.height = 24;
            row.eachCell(cell => {
                cell.font = { name: 'Times New Roman', size: 10, bold: true };
                cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
                cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9E1F2' } };
                cell.border = {
                    top: { style: 'thin' }, left: { style: 'thin' },
                    bottom: { style: 'thin' }, right: { style: 'thin' }
                };
            });
        });

        // Công thức Excel đọc số bằng chữ tiếng Việt tương thích mọi phiên bản Excel
        const buildVietnameseScoreToWordsFormula = (cellRef) => {
            const dv = `CHOOSE(INT(${cellRef})+1,"Không","Một","Hai","Ba","Bốn","Năm","Sáu","Bảy","Tám","Chín","Mười")`;
            const tp = `CHOOSE(ROUND((${cellRef}-INT(${cellRef}))*10,0)+1,"không","một","hai","ba","bốn","năm","sáu","bảy","tám","chín")`;
            return `=IF(${cellRef}="","",IF(ROUND(${cellRef},1)=10,"Mười phẩy không",${dv}&" phẩy "&${tp}))`;
        };

        // Đổ danh sách SV của Hội đồng (để trống các cột điểm G, H, I, J)
        council.students.forEach((sv, idx) => {
            const rNum = 12 + idx;
            const row = ws.getRow(rNum);
            row.values = [
                idx + 1,
                sv.mssv,
                sv.hoTen,
                sv.lop,
                sv.deTai,
                sv.gvhd,
                null, // G: Điểm GVHD (trống)
                null, // H: Điểm Chủ tịch (trống)
                null, // I: Điểm Phản biện (trống)
                null, // J: Điểm Thư ký (trống)
                { formula: `=IF(COUNT(H${rNum}:J${rNum})=3,ROUND(AVERAGE(H${rNum}:J${rNum}),1),"")` }, // K: TB HĐ
                { formula: `=IF(AND(ISNUMBER(G${rNum}),ISNUMBER(K${rNum})),ROUND(G${rNum}*0.3+K${rNum}*0.7,1),"")` }, // L: Điểm tổng
                { formula: buildVietnameseScoreToWordsFormula(`L${rNum}`) } // M: Điểm bằng chữ
            ];

            row.height = 28;
            row.eachCell((cell, colNum) => {
                cell.font = { name: 'Times New Roman', size: 10 };
                cell.border = {
                    top: { style: 'thin' }, left: { style: 'thin' },
                    bottom: { style: 'thin' }, right: { style: 'thin' }
                };
                if ([1, 2, 4, 7, 8, 9, 10, 11, 12].includes(colNum)) {
                    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
                } else {
                    cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
                }
                if ([7, 8, 9, 10, 11, 12].includes(colNum)) {
                    cell.numFmt = '0.0';
                }
            });
        });

        // Chữ ký cuối trang
        const signRow = 12 + council.students.length + 2;
        ws.mergeCells(`B${signRow}:D${signRow}`);
        ws.getCell(`B${signRow}`).value = 'THƯ KÝ HỘI ĐỒNG';
        ws.getCell(`B${signRow}`).font = { name: 'Times New Roman', size: 11, bold: true };
        ws.getCell(`B${signRow}`).alignment = { horizontal: 'center' };

        ws.mergeCells(`I${signRow}:L${signRow}`);
        ws.getCell(`I${signRow}`).value = 'CHỦ TỊCH HỘI ĐỒNG';
        ws.getCell(`I${signRow}`).font = { name: 'Times New Roman', size: 11, bold: true };
        ws.getCell(`I${signRow}`).alignment = { horizontal: 'center' };

        ws.mergeCells(`B${signRow + 4}:D${signRow + 4}`);
        ws.getCell(`B${signRow + 4}`).value = council.thuKy || '';
        ws.getCell(`B${signRow + 4}`).font = { name: 'Times New Roman', size: 11, bold: true };
        ws.getCell(`B${signRow + 4}`).alignment = { horizontal: 'center' };

        ws.mergeCells(`I${signRow + 4}:L${signRow + 4}`);
        ws.getCell(`I${signRow + 4}`).value = council.chuTich || '';
        ws.getCell(`I${signRow + 4}`).font = { name: 'Times New Roman', size: 11, bold: true };
        ws.getCell(`I${signRow + 4}`).alignment = { horizontal: 'center' };

        ws.columns = [
            { width: 6 },  // STT
            { width: 14 }, // MSSV
            { width: 24 }, // Họ tên
            { width: 11 }, // Lớp
            { width: 42 }, // Tên đề tài
            { width: 23 }, // GVHD
            { width: 10 }, // GVHD 30%
            { width: 10 }, // CT
            { width: 10 }, // PB
            { width: 10 }, // TK
            { width: 10 }, // TB HĐ
            { width: 11 }, // Tổng
            { width: 22 }  // Bằng chữ
        ];

        return await wb.xlsx.writeBuffer();
    }

    // =========================================================================
    // 3. GIAO DIỆN MODAL & NÚT BẤM TRONG MENU "📥 Xuất Hồ sơ & Thống kê"
    // =========================================================================
    function mountTriggerButton() {
        const menuSlotHd = document.getElementById('menu-slot-hd');
        let btn = document.getElementById('btnOpenHoidongBundleModal');

        // Nếu Dropdown menu đã sẵn sàng: đưa nút vào đúng nhóm HỒ SƠ HỘI ĐỒNG & PHẢN BIỆN
        if (menuSlotHd) {
            if (!btn) {
                menuSlotHd.insertAdjacentHTML('beforeend', `
                    <button type="button" id="btnOpenHoidongBundleModal"
                            class="dropdown-item d-flex align-items-center gap-2 py-2 fw-semibold small"
                            style="cursor: pointer;">
                        🏛️ Hồ sơ theo Hội đồng
                    </button>`);
                btn = document.getElementById('btnOpenHoidongBundleModal');
                if (btn) btn.addEventListener('click', openModal);
            } else if (btn.parentElement !== menuSlotHd) {
                btn.className = 'dropdown-item d-flex align-items-center gap-2 py-2 fw-semibold small';
                btn.style.cursor = 'pointer';
                menuSlotHd.appendChild(btn);
            }
            return true;
        }

        // Nếu menu Dropdown chưa dựng (chạy trước 150ms): gắn tạm vào thanh tác vụ để không bị sót
        if (!btn) {
            const refBtn = Array.from(document.querySelectorAll('button')).find(
                b => /Xuất Hồ sơ HĐ|Xuất DS Hội đồng|Nhập điểm chấm/i.test(b.textContent || '')
            );
            if (refBtn && refBtn.parentElement) {
                refBtn.parentElement.insertAdjacentHTML('beforeend', `
                    <button type="button" id="btnOpenHoidongBundleModal" class="btn btn-outline-dark btn-sm fw-bold">
                        🏛️ Hồ sơ theo Hội đồng
                    </button>`);
                btn = document.getElementById('btnOpenHoidongBundleModal');
                if (btn) btn.addEventListener('click', openModal);
            }
        }
        return false;
    }

    function injectModalAndButton() {
        // 1. Gắn sự kiện mở Modal cho nút đã được main.js đặt sẵn trong menu dropdown
        const existingBtn = document.getElementById('btnOpenHoidongBundleModal');
        if (existingBtn && !existingBtn.dataset.bound) {
            existingBtn.dataset.bound = '1';
            existingBtn.addEventListener('click', openModal);
        }

        // 2. Chèn HTML của Modal vào cuối trang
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
                                    <li><strong>File Word gộp theo từng SV (ngắt trang từng phiếu):</strong> <code>[SV 1: Biên bản → Phiếu HĐ] → [SV 2: Biên bản → Phiếu HĐ]...</code></li>
                                    <li><strong>File Excel Bảng điểm Hội đồng:</strong> Đầy đủ danh sách SV của Hội đồng, <strong>để trống Thời gian, Phòng/Cơ sở và các cột điểm</strong> để thư ký chấm xong nhập.</li>
                                </ul>
                            </div>

                            <div id="hdBundleAlert" class="alert alert-warning d-none py-2 px-3 mb-2 small"></div>

                            <!-- Thanh lọc & nút xuất -->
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

                            <!-- Thanh chọn tất cả -->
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

                            <!-- Bảng danh sách Hội đồng -->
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

    async function openModal() {
        const modal = bootstrap.Modal.getOrCreateInstance(document.getElementById('modalHoidongBundleExport'));
        modal.show();

        const alertEl = document.getElementById('hdBundleAlert');
        alertEl.classList.add('d-none');

        currentCouncils = await collectGroupedCouncilsFromDOM();
        selectedCouncilKeys.clear();

        const filterSel = document.getElementById('filterHdBundleSelect');
        filterSel.innerHTML = `<option value="__ALL__">-- Tất cả Hội đồng (${currentCouncils.length} HĐ) --</option>` +
            currentCouncils.map(hd => `<option value="${hd.key}">${hd.soHD} (${hd.students.length} SV)</option>`).join('');

        if (currentCouncils.length === 0) {
            alertEl.innerHTML = '⚠️ Chưa có Hội đồng nào có Sinh viên trên màn hình. Vui lòng nạp dữ liệu hoặc xếp Sinh viên vào Hội đồng trước khi xuất.';
            alertEl.classList.remove('d-none');
        } else {
            // Mặc định tick chọn sẵn tất cả Hội đồng để xuất nhanh 1 click
            currentCouncils.forEach(hd => selectedCouncilKeys.add(hd.key));
        }

        renderTable();
    }

    function renderTable() {
        const tbody = document.getElementById('tbodyHdBundles');
        const filterKey = document.getElementById('filterHdBundleSelect').value;
        const kw = normalizeHeader(document.getElementById('searchHdBundleInput').value);

        const filtered = currentCouncils.filter(hd => {
            if (filterKey !== '__ALL__' && hd.key !== filterKey) return false;
            if (kw) {
                const svText = hd.students.map(s => `${s.mssv} ${s.hoTen}`).join(' ');
                const hit = normalizeHeader(`${hd.soHD} ${hd.chuTich} ${hd.phanBien} ${hd.thuKy} ${svText}`).includes(kw);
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
            const svSummary = hd.students.map((s, i) => `${i + 1}. ${s.hoTen} (${s.mssv})`).join(' • ');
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

                // 1. File Word tổng hợp (Cách A: từng SV [Biên bản -> ngắt trang -> Phiếu HĐ])
                const mergedWordBlob = await buildMergedCouncilWordBlob(council, meta);
                folder.file(`BienBan_Va_PhieuCham_${folderName}.docx`, mergedWordBlob);

                // 2. File Excel Bảng điểm riêng của Hội đồng (để trống Thời gian, Địa điểm & Điểm)
                const blankExcelBuf = await buildCouncilBlankScoreExcelBuffer(council, meta);
                folder.file(`Bang_Diem_${folderName}.xlsx`, blankExcelBuf);
            }

            const zipName = chosenCouncils.length === 1
                ? `Ho_So_${sanitizeFileName(chosenCouncils[0].soHD)}.zip`
                : `Ho_So_Theo_Hoi_Dong_${chosenCouncils.length}_HD.zip`;

            const zipBlob = await zip.generateAsync({ type: 'blob' });
            const url = URL.createObjectURL(zipBlob);
            const a = document.createElement('a');
            a.href = url;
            a.download = zipName;
            document.body.appendChild(a);
            a.click();
            a.remove();
            URL.revokeObjectURL(url);
        } catch (err) {
            alert(`⛔ Lỗi xuất hồ sơ theo Hội đồng: ${err.message}`);
            console.error(err);
        } finally {
            btn.innerHTML = oldHtml;
            updateCounters();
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
