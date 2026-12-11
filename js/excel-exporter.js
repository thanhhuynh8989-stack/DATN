// js/excel-exporter.js
// Helper chuẩn hóa danh sách nhiều ngành: tách theo dòng, loại trùng lặp, đảm bảo mỗi ngành nằm trên 1 dòng
function normalizeMultiNganhLines(rawNganh, fallback = '') {
    const rawStr = String(rawNganh ?? '').trim();
    if (!rawStr) return fallback ? [fallback] : [];
    const seen = new Set();
    const lines = [];
    rawStr
        .split(/\r?\n/)
        .map(s => s.trim())
        .filter(Boolean)
        .forEach(item => {
            const key = item.toLowerCase();
            if (!seen.has(key)) {
                seen.add(key);
                lines.push(item);
            }
        });
    return lines.length > 0 ? lines : (fallback ? [fallback] : []);
}

// Helper tính chiều cao dòng phù hợp cho ô chứa nhiều ngành (tính cả trường hợp tên ngành dài tự wrap)
function calcNganhRowHeight(lines, baseHeight = 20, lineHeight = 16, maxCharsPerLine = 68) {
    if (!lines || lines.length === 0) return baseHeight;
    let visualLines = 0;
    lines.forEach(line => {
        visualLines += Math.max(1, Math.ceil(line.length / maxCharsPerLine));
    });
    return Math.max(baseHeight, visualLines * lineHeight + 6);
}

/**
 * Lớp hậu xử lý trước khi xuất file Bảng điểm:
 * - Mở khóa (locked: false) toàn bộ Header (dòng 1 -> 8), Footer chữ ký và các cột nhập điểm
 * - CHỈ khóa bảo vệ (locked: true) cột K, L, M trong vùng dữ liệu Sinh viên (từ dòng 9 đến trước Footer)
 * - Kích hoạt bảo vệ Sheet với mật khẩu "1234"
 */
async function protectColumnsKLMInReportWorkbook(workbook, password = '1234') {
    const LOCKED_COLS = new Set([11, 12, 13]); // Cột K (11), L (12), M (13)

    for (const ws of workbook.worksheets) {
        const maxRow = Math.max(ws.rowCount || 0, 20);
        const maxCol = Math.max(ws.columnCount || 0, 15);

        // Xác định dòng bắt đầu của Footer ("Đà Nẵng, ngày ...") để không khóa vùng chữ ký
        let footerStartRow = maxRow + 1;
        for (let r = 9; r <= maxRow; r++) {
            const valL = String(ws.getRow(r).getCell(12).value || '').trim();
            if (valL.startsWith('Đà Nẵng, ngày')) {
                footerStartRow = r;
                break;
            }
        }
        const dataStartRow = 9;
        const dataEndRow = Math.max(dataStartRow - 1, footerStartRow - 2);

        // 1. Mặc định mở khóa toàn bộ các cột
        for (let c = 1; c <= maxCol; c++) {
            ws.getColumn(c).protection = { locked: false };
        }

        // 2. Chỉ khóa cột K, L, M nằm trong vùng dữ liệu Sinh viên [dataStartRow .. dataEndRow]
        for (let r = 1; r <= maxRow; r++) {
            const row = ws.getRow(r);
            const isStudentDataRow = (r >= dataStartRow && r <= dataEndRow);

            for (let c = 1; c <= maxCol; c++) {
                const cell = row.getCell(c);
                const shouldLock = isStudentDataRow && LOCKED_COLS.has(c);
                cell.protection = {
                    locked: shouldLock,
                    hidden: false
                };
            }
        }

        // 3. Bật khóa bảo vệ Sheet với mật khẩu "1234"
        await ws.protect(password, {
            selectLockedCells: true,
            selectUnlockedCells: true,
            formatCells: false,
            formatColumns: false,
            formatRows: false,
            insertColumns: false,
            insertRows: false,
            insertHyperlinks: false,
            deleteColumns: false,
            deleteRows: false,
            sort: false,
            autoFilter: false,
            pivotTables: false
        });
    }
}

export async function exportExcelReport(exportData, meta = {}) {
    if (typeof ExcelJS === 'undefined') {
        alert("Thiếu thư viện ExcelJS từ lib/exceljs.min.js");
        return;
    }
    const workbook = await buildExcelReportWorkbook(exportData, meta);

    // Chèn lớp hậu xử lý khóa riêng cột K, L, M với mật khẩu 1234 ngay trước khi xuất file
    await protectColumnsKLMInReportWorkbook(workbook, '1234');

    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
    saveAs(blob, "Bang_Diem_Tong_Hop_DATN.xlsx");
}

// Chuẩn hóa điểm (chấp nhận dấu . hoặc , | trả về null nếu trống)
function parseScoreNum(rawVal) {
    const str = String(rawVal ?? '').trim().replace(',', '.');
    if (str === '') return null;
    const num = parseFloat(str);
    if (isNaN(num)) return null;
    const clamped = Math.min(10, Math.max(0, num));
    return Number(clamped.toFixed(1));
}

// Đọc điểm thập phân 1 chữ số thang 10 thành chữ tiếng Việt (VD: 8.6 -> "tám phẩy sáu", 7.0 -> "bảy phẩy không")
function scoreToVietnameseWords(scoreNum) {
    if (scoreNum === null || scoreNum === undefined || isNaN(Number(scoreNum))) return '';
    const digitWords = ['không', 'một', 'hai', 'ba', 'bốn', 'năm', 'sáu', 'bảy', 'tám', 'chín', 'mười'];
    const clamped = Math.min(10, Math.max(0, Number(scoreNum)));
    const fixedStr = clamped.toFixed(1);
    const [intPartStr, decPartStr] = fixedStr.split('.');
    const intPart = parseInt(intPartStr, 10);
    const decPart = parseInt(decPartStr, 10);

    const intWord = digitWords[intPart] ?? String(intPart);
    const decWord = digitWords[decPart] ?? String(decPart);
    const sentence = `${intWord} phẩy ${decWord}`;
    return sentence.charAt(0).toUpperCase() + sentence.slice(1);
}

// Sinh công thức Excel động chuyển giá trị ở cột SỐ (ví dụ L9) thành chữ tiếng Việt ngay trong Excel
function buildExcelVietnameseScoreFormula(scoreCellRef) {
    const wordsArr = '{"Không","Một","Hai","Ba","Bốn","Năm","Sáu","Bảy","Tám","Chín","Mười"}';
    const decWordsArr = '{"không","một","hai","ba","bốn","năm","sáu","bảy","tám","chín"}';
    const intPartExpr = `INT(ROUND(${scoreCellRef},1))`;
    const decPartExpr = `MOD(ROUND(${scoreCellRef}*10,0),10)`;
    return `IF(ISNUMBER(${scoreCellRef}), INDEX(${wordsArr}, ${intPartExpr}+1) & " phẩy " & INDEX(${decWordsArr}, ${decPartExpr}+1), "")`;
}

// Chuẩn hóa ngày tháng về định dạng dd/mm/yyyy (VD: "2026-12-24" -> "24/12/2026")
function formatDateDDMMYYYY(rawDate) {
    const str = String(rawDate ?? '').trim();
    if (!str) return '';
    // Dạng ISO yyyy-mm-dd hoặc yyyy/mm/dd (có thể kèm giờ phía sau)
    const isoMatch = str.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:\b|T|\s)/);
    if (isoMatch) {
        const [, yyyy, mm, dd] = isoMatch;
        return `${dd.padStart(2, '0')}/${mm.padStart(2, '0')}/${yyyy}`;
    }
    // Dạng dd-mm-yyyy hoặc dd/mm/yyyy
    const vnMatch = str.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/);
    if (vnMatch) {
        const [, dd, mm, yyyy] = vnMatch;
        return `${dd.padStart(2, '0')}/${mm.padStart(2, '0')}/${yyyy}`;
    }
    return str;
}

// Chuẩn hóa không dấu tiếng Việt & loại ký tự cấm của tên Sheet Excel (\ / ? * [ ] :)
function toSafeExcelSheetPart(str) {
    return String(str || '')
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '')
        .replace(/đ/g, 'd')
        .replace(/Đ/g, 'D')
        .replace(/[\\/?*\[\]:]/g, '-')
        .replace(/[^a-zA-Z0-9_-]/g, '')
        .trim();
}

// Tạo tên sheet duy nhất <= 31 ký tự chuẩn Excel
function makeUniqueSheetName(baseName, usedNamesSet) {
    const cleanBase = (baseName || 'BangDiem').substring(0, 31);
    if (!usedNamesSet.has(cleanBase.toLowerCase())) {
        usedNamesSet.add(cleanBase.toLowerCase());
        return cleanBase;
    }
    let idx = 2;
    while (true) {
        const suffix = `_${idx}`;
        const candidate = `${cleanBase.substring(0, 31 - suffix.length)}${suffix}`;
        if (!usedNamesSet.has(candidate.toLowerCase())) {
            usedNamesSet.add(candidate.toLowerCase());
            return candidate;
        }
        idx++;
    }
}

// Phân tích chuỗi giờ (VD: "07:30", "13h00", "7h30 - 11h30") thành số phút từ 00:00 & chuẩn HH:mm
function parseTimeMinutes(rawTime) {
    const str = String(rawTime || '').trim();
    if (!str || str === '--:--') return null;
    const startPart = str.split(/[-–]/)[0].trim();
    const match = startPart.match(/(\d{1,2})\s*[:hH]\s*(\d{1,2})?/);
    if (!match) return null;
    const hh = parseInt(match[1], 10);
    const mm = parseInt(match[2] || '0', 10);
    if (isNaN(hh) || isNaN(mm) || hh < 0 || hh > 23 || mm < 0 || mm > 59) return null;
    return {
        totalMins: hh * 60 + mm,
        formatted: `${String(hh).padStart(2, '0')}:${String(mm).padStart(2, '0')}`
    };
}

// Xác định Buổi dựa trên số phút chuẩn (Sáng < 12:00, Chiều 12:00 - 17:59, Tối >= 18:00)
// Xác định Buổi dựa trên số phút chuẩn (Sáng < 12:00, Chiều 12:00 - 17:29, Tối >= 17:30)
function detectSessionPeriod(rawTime) {
    const parsed = parseTimeMinutes(rawTime);
    if (!parsed) return null;
    if (parsed.totalMins < 12 * 60) return { label: 'Sáng', code: 'Sang', order: 1 };
    if (parsed.totalMins < (17 * 60 + 30)) return { label: 'Chiều', code: 'Chieu', order: 2 };
    return { label: 'Tối', code: 'Toi', order: 3 };
}

// Làm sạch giá trị placeholder nếu người dùng chưa chọn cơ sở / phòng
function cleanLocationField(val) {
    const s = String(val || '').trim();
    if (!s || /^--\s*chọn/i.test(s) || /^phòng\s*\(/i.test(s)) return '';
    return s;
}

// 1. WORKBOOK BẢNG ĐIỂM TỔNG HỢP
// Quy tắc gom nhóm:
// - Đã có Giờ (xác định được Buổi) + Ngày: gom chung 1 sheet nếu giống nhau đồng thời cả 4 yếu tố:
//   (Buổi, Ngày, Phòng, Cơ sở) — kể cả khi Phòng và/hoặc Cơ sở cùng để trống ("")!
// - Nếu khác bất kỳ yếu tố nào trong 4 yếu tố trên (VD: cùng giờ + ngày, cùng trống phòng nhưng khác cơ sở) -> tách sheet riêng.
// - Nếu chưa có Giờ hoặc chưa có Ngày (chưa xếp lịch) -> tách riêng mỗi Hội đồng 1 sheet.
export async function buildExcelReportWorkbook(exportData, meta = {}) {
    const workbook = new ExcelJS.Workbook();
    const sheetsMap = {};
    const usedSheetNames = new Set();
    const DOTS = '..................................';

    const metaNganhLines = normalizeMultiNganhLines(meta.nganh, '');

    exportData.forEach(item => {
        const parsedTime = parseTimeMinutes(item.gio);
        const period = detectSessionPeriod(item.gio);
        const ngayNorm = formatDateDDMMYYYY(item.ngay);
        const phongClean = cleanLocationField(item.phong);
        const coSoClean = cleanLocationField(item.dia_diem);
        const hdKey = String(item.so_hd || 'HĐ').trim();

        // Chỉ cần có Giờ (để biết Buổi) và Ngày là đủ điều kiện so sánh gom nhóm 4 yếu tố (Buổi + Ngày + Phòng + Cơ sở)
        const hasDateAndSession = Boolean(parsedTime && period && ngayNorm);

        const groupKey = hasDateAndSession
            ? [
                'SCHEDULED',
                period.code,
                ngayNorm,
                phongClean.toLowerCase(), // "" nếu trống -> hai HĐ cùng trống phòng sẽ khớp nhau
                coSoClean.toLowerCase()   // "" nếu trống -> hai HĐ cùng trống cơ sở sẽ khớp nhau; khác cơ sở sẽ tách riêng
            ].join('||')
            : `UNSCHEDULED_HD||${hdKey}`;

        if (!sheetsMap[groupKey]) {
            let rawSheetName = '';
            if (hasDateAndSession) {
                const datePart = ngayNorm.slice(0, 5).replace(/\//g, '-');
                const roomPart = phongClean ? `P${toSafeExcelSheetPart(phongClean)}` : 'PTrong';
                const locPart = coSoClean ? toSafeExcelSheetPart(coSoClean) : 'CSTrong';
                rawSheetName = `${period.code}_${datePart}_${roomPart}_${locPart}`;
            } else {
                const hdNumMatch = hdKey.match(/\d+/);
                const hdShort = hdNumMatch ? `HD${hdNumMatch[0]}` : toSafeExcelSheetPart(hdKey);
                const dateSuffix = ngayNorm ? `_${ngayNorm.slice(0, 5).replace(/\//g, '-')}` : '';
                rawSheetName = `${hdShort}${dateSuffix}`;
            }

            const uniqueSheetName = makeUniqueSheetName(rawSheetName, usedSheetNames);

            sheetsMap[groupKey] = {
                sheetName: uniqueSheetName,
                isScheduled: hasDateAndSession,
                periodOrder: period ? period.order : 9,
                ngaySortKey: ngayNorm ? ngayNorm.split('/').reverse().join('') : '99999999',
                hdSortKey: hdKey,
                nganhSet: new Set(metaNganhLines.map(s => s.toUpperCase())),
                nganhOrdered: metaNganhLines.map(s => s.toUpperCase()),
                phong: phongClean,
                ngay: ngayNorm,
                diaDiem: coSoClean,
                minTimeObj: parsedTime || null,
                hoidongs: {}
            };
        }

        const bucket = sheetsMap[groupKey];

        // Lấy giờ bắt đầu sớm nhất trong toàn bộ buổi của sheet này
        if (parsedTime) {
            if (!bucket.minTimeObj || parsedTime.totalMins < bucket.minTimeObj.totalMins) {
                bucket.minTimeObj = parsedTime;
            }
        }

        normalizeMultiNganhLines(item.nganh, '').forEach(ng => {
            const up = ng.toUpperCase();
            if (!bucket.nganhSet.has(up)) {
                bucket.nganhSet.add(up);
                bucket.nganhOrdered.push(up);
            }
        });

        if (!bucket.hoidongs[hdKey]) {
            bucket.hoidongs[hdKey] = {
                soHD: item.so_hd,
                chuTich: item.chu_tich,
                phanBien: item.phan_bien,
                thuKy: item.thu_ky,
                minTimeMins: parsedTime ? parsedTime.totalMins : 9999,
                students: []
            };
        } else if (parsedTime && parsedTime.totalMins < bucket.hoidongs[hdKey].minTimeMins) {
            bucket.hoidongs[hdKey].minTimeMins = parsedTime.totalMins;
        }

        bucket.hoidongs[hdKey].students.push(item);
    });

    const thinBorder = { top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' } };
    const admCfg = window.appAdminConfig || {};
    const uniName = (admCfg.universityName || 'ĐẠI HỌC DUY TÂN').toUpperCase();
    const schoolName = (admCfg.schoolName || 'TRƯỜNG CÔNG NGHỆ VÀ KỸ THUẬT').toUpperCase();

    // Sắp xếp thứ tự các sheet: Ngày tăng dần -> Sáng/Chiều/Tối -> Giờ sớm nhất -> Số HĐ
    const sortedSheetKeys = Object.keys(sheetsMap).sort((a, b) => {
        const sA = sheetsMap[a];
        const sB = sheetsMap[b];
        if (sA.ngaySortKey !== sB.ngaySortKey) return sA.ngaySortKey.localeCompare(sB.ngaySortKey);
        if (sA.periodOrder !== sB.periodOrder) return sA.periodOrder - sB.periodOrder;
        const tA = sA.minTimeObj ? sA.minTimeObj.totalMins : 9999;
        const tB = sB.minTimeObj ? sB.minTimeObj.totalMins : 9999;
        if (tA !== tB) return tA - tB;
        return String(sA.hdSortKey).localeCompare(String(sB.hdSortKey), 'vi', { numeric: true });
    });

    sortedSheetKeys.forEach(sheetKey => {
        const sheetData = sheetsMap[sheetKey];
        const ws = workbook.addWorksheet(sheetData.sheetName, { views: [{ showGridLines: true }] });
        let currentRow = 1;

        // =========================================================================
        // 1. HEADER CHUNG (DÒNG 1 -> 5)
        // =========================================================================
        ws.mergeCells(`A${currentRow}:C${currentRow + 2}`);
        const schoolHeaderCell = ws.getCell(`A${currentRow}`);
        schoolHeaderCell.value = `BỘ GIÁO DỤC VÀ ĐÀO TẠO\n${uniName}\n${schoolName}`;
        schoolHeaderCell.font = { name: 'Times New Roman', size: 13, bold: true };
        schoolHeaderCell.alignment = { horizontal: 'center', vertical: 'top', wrapText: true };

        ws.mergeCells(`D${currentRow}:O${currentRow}`);
        ws.getCell(`D${currentRow}`).value = 'BẢNG ĐIỂM GHI KẾT QUẢ BẢO VỆ ĐỒ ÁN TỐT NGHIỆP';
        ws.getCell(`D${currentRow}`).font = { name: 'Times New Roman', size: 13, bold: true };
        ws.getCell(`D${currentRow}`).alignment = { horizontal: 'left', vertical: 'middle' };

        const nganhLines = sheetData.nganhOrdered.length > 0 ? sheetData.nganhOrdered : [DOTS];
        const nganhFormattedText = nganhLines.length === 1
            ? `NGÀNH :   ${nganhLines[0]}`
            : `NGÀNH :   ${nganhLines.join('\n                 ')}`;

        const nganhRowNum = currentRow + 1;
        ws.mergeCells(`D${nganhRowNum}:O${nganhRowNum}`);
        const cellNganh = ws.getCell(`D${nganhRowNum}`);
        cellNganh.value = nganhFormattedText;
        cellNganh.font = { name: 'Times New Roman', size: 11, bold: true };
        cellNganh.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
        ws.getRow(nganhRowNum).height = calcNganhRowHeight(nganhLines, 20, 16, 75);

        const dotThangStr = (meta.dotThang || '').trim() || '......';
        const namChamStr = (meta.namCham || '').trim() || '........';
        const soQDStr = (meta.soQD || '').trim() || DOTS;
        const ngayKyQDStr = formatDateDDMMYYYY(meta.ngayKyQD) || '................';

        ws.getCell(`D${currentRow + 2}`).value = `Đợt:            Tháng ${dotThangStr}`;
        ws.getCell(`D${currentRow + 2}`).font = { name: 'Times New Roman', size: 11, bold: true };
        ws.getCell(`F${currentRow + 2}`).value = `Năm : ${namChamStr}`;
        ws.getCell(`F${currentRow + 2}`).font = { name: 'Times New Roman', size: 11, bold: true };

        ws.getCell(`D${currentRow + 3}`).value = `Hội đồng bảo vệ kèm theo Quyết định số  ${soQDStr}`;
        ws.getCell(`D${currentRow + 3}`).font = { name: 'Times New Roman', size: 11, bold: true };
        ws.getCell(`L${currentRow + 3}`).value = `ký ngày    ${ngayKyQDStr}`;
        ws.getCell(`L${currentRow + 3}`).font = { name: 'Times New Roman', size: 11, bold: true };

        const gioStr = sheetData.minTimeObj ? sheetData.minTimeObj.formatted : '......';
        const ngayStr = sheetData.ngay || '................';
        const phongStr = sheetData.phong || '......';
        const diaDiemStr = sheetData.diaDiem || DOTS;

        ws.getCell(`D${currentRow + 4}`).value = `Thời gian:  ${gioStr} ngày ${ngayStr}`;
        ws.getCell(`D${currentRow + 4}`).font = { name: 'Times New Roman', size: 11, bold: true };

        ws.getCell(`G${currentRow + 4}`).value = `Địa điểm: Phòng ${phongStr}, cơ sở ${diaDiemStr}`;
        ws.getCell(`G${currentRow + 4}`).font = { name: 'Times New Roman', size: 11, bold: true };

        currentRow += 6;

        // =========================================================================
        // 2. TIÊU ĐỀ CỘT BẢNG (DÒNG 7 & 8)
        // =========================================================================
        const hRow1 = currentRow;
        const hRow2 = currentRow + 1;

        ws.getRow(hRow1).height = 25;
        ws.getRow(hRow2).height = 25;

        ws.getCell(`A${hRow1}`).value = "STT";
        ws.getCell(`B${hRow1}`).value = "MSSV";
        ws.getCell(`C${hRow1}`).value = "HỌ VÀ TÊN SINH VIÊN";
        ws.getCell(`D${hRow1}`).value = "KHÓA";
        ws.getCell(`E${hRow1}`).value = "TÊN GVHD";
        ws.getCell(`F${hRow1}`).value = "ĐIỂM GVHD (30%)";
        ws.getCell(`G${hRow1}`).value = "ĐIỂM CỦA THÀNH VIÊN HĐ";
        ws.getCell(`L${hRow1}`).value = "ĐIỂM TỔNG KẾT 100%";
        ws.getCell(`N${hRow1}`).value = "TÊN THÀNH VIÊN HĐ THEO CHỨC DANH";
        ws.getCell(`O${hRow1}`).value = "THÀNH VIÊN HĐ KÝ TÊN";

        ws.getCell(`G${hRow2}`).value = "CT";
        ws.getCell(`H${hRow2}`).value = "PB";
        ws.getCell(`I${hRow2}`).value = "UV";
        ws.getCell(`J${hRow2}`).value = "TK";
        ws.getCell(`K${hRow2}`).value = "ĐHĐ 70%";
        ws.getCell(`L${hRow2}`).value = "SỐ";
        ws.getCell(`M${hRow2}`).value = "CHỮ";

        ws.mergeCells(`A${hRow1}:A${hRow2}`);
        ws.mergeCells(`B${hRow1}:B${hRow2}`);
        ws.mergeCells(`C${hRow1}:C${hRow2}`);
        ws.mergeCells(`D${hRow1}:D${hRow2}`);
        ws.mergeCells(`E${hRow1}:E${hRow2}`);
        ws.mergeCells(`F${hRow1}:F${hRow2}`);
        ws.mergeCells(`G${hRow1}:K${hRow1}`);
        ws.mergeCells(`L${hRow1}:M${hRow1}`);
        ws.mergeCells(`N${hRow1}:N${hRow2}`);
        ws.mergeCells(`O${hRow1}:O${hRow2}`);

        for (let r = hRow1; r <= hRow2; r++) {
            for (let col = 1; col <= 15; col++) {
                const cell = ws.getCell(r, col);
                cell.font = { name: 'Times New Roman', size: 9, bold: true };
                cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
                cell.border = thinBorder;
            }
        }

        currentRow += 2;
        let globalSvIdx = 1;

        const sortedHdKeys = Object.keys(sheetData.hoidongs).sort((a, b) => {
            const hA = sheetData.hoidongs[a];
            const hB = sheetData.hoidongs[b];
            if (hA.minTimeMins !== hB.minTimeMins) return hA.minTimeMins - hB.minTimeMins;
            return String(hA.soHD || '').localeCompare(String(hB.soHD || ''), 'vi', { numeric: true });
        });

        // =========================================================================
        // 3. DỮ LIỆU SINH VIÊN & THÀNH VIÊN HỘI ĐỒNG
        // =========================================================================
        sortedHdKeys.forEach((hdKey) => {
            const grp = sheetData.hoidongs[hdKey];
            const startStudentRow = currentRow;

            grp.students.forEach((sv) => {
                const startR = currentRow;
                const endR = startR + 2;

                ws.getCell(`A${startR}`).value = globalSvIdx++;
                ws.getCell(`B${startR}`).value = sv.ma_sv;
                ws.getCell(`C${startR}`).value = sv.ho_ten;
                ws.getCell(`D${startR}`).value = sv.lop;
                ws.getCell(`E${startR}`).value = sv.gvhd;

                const diemGVHD = parseScoreNum(sv.diem_gvhd);
                const diemCT = parseScoreNum(sv.diem_ct);
                const diemPB = parseScoreNum(sv.diem_pb);
                const diemTK = parseScoreNum(sv.diem_tk);

                ws.getCell(`F${startR}`).value = diemGVHD !== null ? diemGVHD : '';
                ws.getCell(`G${startR}`).value = diemCT !== null ? diemCT : '';
                ws.getCell(`H${startR}`).value = diemPB !== null ? diemPB : '';
                ws.getCell(`I${startR}`).value = '-';
                ws.getCell(`J${startR}`).value = diemTK !== null ? diemTK : '';

                const hdScores = [diemCT, diemPB, diemTK].filter(v => v !== null);
                const avgHD = hdScores.length > 0
                    ? Number((hdScores.reduce((a, b) => a + b, 0) / hdScores.length).toFixed(1))
                    : null;
                const finalTongKet = (diemGVHD !== null && avgHD !== null)
                    ? ((diemGVHD < 5.5 || avgHD < 5.5) ? 0 : Number((diemGVHD * 0.3 + avgHD * 0.7).toFixed(1)))
                    : null;

                ws.getCell(`K${startR}`).value = {
                    formula: `IF(COUNT(G${startR}:J${startR})>0, ROUND(AVERAGE(G${startR}:J${startR}), 1), "")`,
                    result: avgHD !== null ? avgHD : undefined
                };
                ws.getCell(`L${startR}`).value = {
                    formula: `IF(AND(ISNUMBER(F${startR}), ISNUMBER(K${startR})), IF(OR(F${startR}<5.5, K${startR}<5.5), 0, ROUND(F${startR}*0.3 + K${startR}*0.7, 1)), "")`,
                    result: finalTongKet !== null ? finalTongKet : undefined
                };

                const precomputedWord = finalTongKet !== null
                    ? scoreToVietnameseWords(finalTongKet)
                    : (sv.diem_chu || undefined);

                ws.getCell(`M${startR}`).value = {
                    formula: buildExcelVietnameseScoreFormula(`L${startR}`),
                    result: precomputedWord
                };

                ['F', 'G', 'H', 'J', 'K', 'L'].forEach(colLetter => {
                    ws.getCell(`${colLetter}${startR}`).numFmt = '0.0';
                });

                ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M'].forEach(col => {
                    ws.mergeCells(`${col}${startR}:${col}${endR}`);
                });

                // Kiểm tra chênh lệch điểm thành viên HĐ (CT, PB, TK) so với ĐTB Hội đồng (avgHD)
                const hasScoreDeviationOver1 = (avgHD !== null && hdScores.length >= 2)
                    ? hdScores.some(sc => Math.abs(sc - avgHD) > 1.0001)
                    : false;

                const deviationFill = {
                    type: 'pattern',
                    pattern: 'solid',
                    fgColor: { argb: 'FFFFF2CC' } // Vàng cam nhạt nổi bật
                };

                for (let r = startR; r <= endR; r++) {
                    for (let col = 1; col <= 13; col++) {
                        const cell = ws.getCell(r, col);
                        cell.border = thinBorder;
                        cell.font = {
                            name: 'Times New Roman',
                            size: 10,
                            bold: hasScoreDeviationOver1 && (col >= 7 && col <= 11),
                            color: (hasScoreDeviationOver1 && col >= 7 && col <= 11)
                                ? { argb: 'FFC00000' } // Chữ đỏ đậm ở cụm điểm HĐ bị lệch
                                : undefined
                        };
                        if (hasScoreDeviationOver1) {
                            cell.fill = deviationFill;
                        }
                        if (col === 3 || col === 5) {
                            cell.alignment = { horizontal: 'left', vertical: 'middle' };
                        } else {
                            cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: col === 13 };
                        }
                    }
                }
                
                currentRow += 3;
            });

            const endStudentRow = currentRow - 1;

            if (startStudentRow <= endStudentRow) {
                const totalRows = (endStudentRow - startStudentRow + 1);
                const step = Math.floor(totalRows / 3);

                const r1_start = startStudentRow;
                const r1_end = r1_start + step - 1;
                const r2_start = r1_end + 1;
                const r2_end = r2_start + step - 1;
                const r3_start = r2_end + 1;
                const r3_end = endStudentRow;

                ws.mergeCells(`N${r1_start}:N${r1_end}`);
                ws.getCell(`N${r1_start}`).value = `CT: ${grp.chuTich || ''}`;

                ws.mergeCells(`N${r2_start}:N${r2_end}`);
                ws.getCell(`N${r2_start}`).value = `UVPB: ${grp.phanBien || ''}`;

                ws.mergeCells(`N${r3_start}:N${r3_end}`);
                ws.getCell(`N${r3_start}`).value = `UVTK: ${grp.thuKy || ''}`;

                ws.mergeCells(`O${startStudentRow}:O${endStudentRow}`);
                ws.getCell(`O${startStudentRow}`).value = "";

                for (let r = startStudentRow; r <= endStudentRow; r++) {
                    const cellN = ws.getCell(`N${r}`);
                    cellN.border = thinBorder;
                    cellN.font = { name: 'Times New Roman', size: 11, bold: true };
                    cellN.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };

                    const cellO = ws.getCell(`O${r}`);
                    cellO.border = thinBorder;
                }
            }
        });

        // =========================================================================
        // 3.5. CONDITIONAL FORMATTING TOÀN BẢNG (HỖ TRỢ CHUẨN Ô GỘP 3 DÒNG/SV)
        // =========================================================================
        const firstDataRow = 9;
        const lastDataRow = currentRow - 1;
        if (lastDataRow >= firstDataRow) {
            // Công thức xác định dòng gốc của cụm 3 dòng hiện tại: R0 = 9 + INT((ROW()-9)/3)*3
            const baseOffset = `INT((ROW()-${firstDataRow})/3)*3`;
            const refG = `OFFSET($G$${firstDataRow},${baseOffset},0)`;
            const refH = `OFFSET($H$${firstDataRow},${baseOffset},0)`;
            const refI = `OFFSET($I$${firstDataRow},${baseOffset},0)`;
            const refJ = `OFFSET($J$${firstDataRow},${baseOffset},0)`;
            const refK = `OFFSET($K$${firstDataRow},${baseOffset},0)`;

            ws.addConditionalFormatting({
                ref: `A${firstDataRow}:M${lastDataRow}`,
                rules: [
                    {
                        type: 'expression',
                        priority: 1,
                        formulae: [
                            `AND(COUNT(${refG}:${refJ})>=2, OR(AND(ISNUMBER(${refG}),ABS(${refG}-${refK})>1), AND(ISNUMBER(${refH}),ABS(${refH}-${refK})>1), AND(ISNUMBER(${refI}),ABS(${refI}-${refK})>1), AND(ISNUMBER(${refJ}),ABS(${refJ}-${refK})>1)))`
                        ],
                        style: {
                            fill: {
                                type: 'pattern',
                                pattern: 'solid',
                                fgColor: { argb: 'FFFFF2CC' },
                                bgColor: { argb: 'FFFFF2CC' }
                            },
                            font: {
                                name: 'Times New Roman',
                                color: { argb: 'FFC00000' },
                                bold: true
                            }
                        }
                    }
                ]
            });
        }

        // =========================================================================
        // 4. FOOTER CHỮ KÝ
        // =========================================================================
        currentRow += 1;
        ws.mergeCells(`L${currentRow}:O${currentRow}`);
        ws.getCell(`L${currentRow}`).value = `Đà Nẵng, ngày ..... tháng .... năm .......`;
        ws.getCell(`L${currentRow}`).font = { name: 'Times New Roman', size: 10, italic: true };
        ws.getCell(`L${currentRow}`).alignment = { horizontal: 'center' };

        currentRow += 1;
        ws.mergeCells(`A${currentRow}:C${currentRow}`);
        ws.getCell(`A${currentRow}`).value = 'TRƯỞNG KHOA';
        ws.getCell(`A${currentRow}`).font = { name: 'Times New Roman', size: 11, bold: true };
        ws.getCell(`A${currentRow}`).alignment = { horizontal: 'center' };

        ws.mergeCells(`E${currentRow}:H${currentRow}`);
        ws.getCell(`E${currentRow}`).value = 'TRƯỜNG PHÒNG TỔNG HỢP';
        ws.getCell(`E${currentRow}`).font = { name: 'Times New Roman', size: 11, bold: true };
        ws.getCell(`E${currentRow}`).alignment = { horizontal: 'center' };

        ws.mergeCells(`L${currentRow}:O${currentRow}`);
        ws.getCell(`L${currentRow}`).value = 'HIỆU TRƯỞNG TRƯỜNG CN&KT';
        ws.getCell(`L${currentRow}`).font = { name: 'Times New Roman', size: 11, bold: true };
        ws.getCell(`L${currentRow}`).alignment = { horizontal: 'center' };

        ws.getColumn(1).width = 5;
        ws.getColumn(2).width = 14;
        ws.getColumn(3).width = 24;
        ws.getColumn(4).width = 10;
        ws.getColumn(5).width = 24;
        ws.getColumn(6).width = 11;
        ws.getColumn(7).width = 5;
        ws.getColumn(8).width = 5;
        ws.getColumn(9).width = 5;
        ws.getColumn(10).width = 5;
        ws.getColumn(11).width = 8;
        ws.getColumn(12).width = 8;
        ws.getColumn(13).width = 16;
        ws.getColumn(14).width = 28;
        ws.getColumn(15).width = 15;
    });

    return workbook;
}

// Helper: Gom nhóm các HĐ trùng nhau (cùng tên/số HĐ hoặc cùng bộ Thành viên & Chức danh), gộp thời gian và đánh lại số 1, 2, 3...
function consolidateAndRenumberHoidongs(exportData) {
    const groups = [];
    const keyToGroup = new Map();
    const renumberLogs = [];

    exportData.forEach(item => {
        const hdTitleKey = String(item.so_hd || '').trim().toUpperCase();
        const memKey = `${item.chu_tich_id || item.chu_tich}|${item.phan_bien_id || item.phan_bien}|${item.thu_ky_id || item.thu_ky}`;
        const groupKey = `${hdTitleKey}__${memKey}`;

        const timeInfo = [item.gio ? item.gio.replace(':', 'h') : '', item.ngay].filter(Boolean).join(' ngày ');
        const placeInfo = [item.phong ? `Phòng ${item.phong}` : '', item.dia_diem].filter(Boolean).join(', ');
        const fullTimeLabel = [timeInfo, placeInfo].filter(Boolean).join(' - ');

        if (!keyToGroup.has(groupKey)) {
            const newGroup = {
                originalTitle: item.so_hd,
                chuTich: item.chu_tich,
                phanBien: item.phan_bien,
                thuKy: item.thu_ky,
                chuTichID: item.chu_tich_id || '',
                phanBienID: item.phan_bien_id || '',
                thuKyID: item.thu_ky_id || '',
                chuTichDonVi: item.chu_tich_don_vi || 'Đại học Duy Tân',
                phanBienDonVi: item.phan_bien_don_vi || 'Đại học Duy Tân',
                thuKyDonVi: item.thu_ky_don_vi || 'Đại học Duy Tân',
                timeLabels: fullTimeLabel ? [fullTimeLabel] : [],
                students: []
            };
            keyToGroup.set(groupKey, newGroup);
            groups.push(newGroup);
        } else {
            const existing = keyToGroup.get(groupKey);
            if (fullTimeLabel && !existing.timeLabels.includes(fullTimeLabel)) {
                existing.timeLabels.push(fullTimeLabel);
            }
        }

        const grp = keyToGroup.get(groupKey);
        if (!item.isEmptyHD && (item.ma_sv || item.ho_ten)) {
            if (!grp.students.some(s => s.ma_sv === item.ma_sv)) {
                grp.students.push(item);
            }
        }
    });

    groups.forEach((grp, idx) => {
        const newNum = idx + 1;
        grp.finalNumber = newNum;
        grp.mergedTimeText = grp.timeLabels.join('\n');

        const oldNumMatch = String(grp.originalTitle || '').match(/\d+/);
        const oldNum = oldNumMatch ? oldNumMatch[0] : grp.originalTitle;
        if (String(oldNum) !== String(newNum) || grp.timeLabels.length > 1) {
            renumberLogs.push(
                `• "${grp.originalTitle}" → Đánh số lại thành Hội đồng ${newNum}` +
                (grp.timeLabels.length > 1 ? ` (Đã gộp chung ${grp.timeLabels.length} ca bảo vệ)` : '')
            );
        }
    });

    return { groups, renumberLogs };
}

// 2. WORKBOOK DANH SÁCH HỘI ĐỒNG ĐÃ LẬP (GỘP HĐ TRÙNG & ĐÁNH LẠI SỐ 1, 2, 3...)
export async function buildDSDBWorkbook(exportData, meta = {}) {
    const workbook = new ExcelJS.Workbook();
    const ws = workbook.addWorksheet("DS_Hoi_Dong_Da_Lap", { views: [{ showGridLines: true }] });

    const thinBorder = { top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' } };
    const admCfg = window.appAdminConfig || {};
    const uniName = (admCfg.universityName || 'ĐẠI HỌC DUY TÂN').toUpperCase();

    // 1. Trích xuất danh sách các Lớp duy nhất từ toàn bộ Sinh viên để điền vào mục KHÓA
    const uniqueClasses = [...new Set(
        exportData
            .map(item => (item.lop || '').trim())
            .filter(lop => lop.length > 0)
    )];
    const khoaListStr = uniqueClasses.length > 0 ? uniqueClasses.join(' + ') : '................';

    // 2. Gom nhóm & đánh lại số Hội đồng 1, 2, 3...
    const { groups, renumberLogs } = consolidateAndRenumberHoidongs(exportData);

    // 3. HEADER QUỐC HIỆU & TIÊU ĐỀ (Dòng 1 -> 5, giãn đều từ A đến J)
    ws.mergeCells('A1:C1');
    ws.getCell('A1').value = 'BỘ GIÁO DỤC & ĐÀO TẠO';
    ws.getCell('A1').font = { name: 'Times New Roman', size: 12, bold: true };
    ws.getCell('A1').alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells('F1:J1');
    ws.getCell('F1').value = 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM';
    ws.getCell('F1').font = { name: 'Times New Roman', size: 12, bold: true };
    ws.getCell('F1').alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells('A2:C2');
    ws.getCell('A2').value = uniName;
    ws.getCell('A2').font = { name: 'Times New Roman', size: 12, bold: true };
    ws.getCell('A2').alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells('F2:J2');
    ws.getCell('F2').value = 'Độc lập - Tự do - Hạnh phúc';
    ws.getCell('F2').font = { name: 'Times New Roman', size: 12, bold: true };
    ws.getCell('F2').alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells('A4:J4');
    const titleText = `DANH SÁCH HỘI ĐỒNG BẢO VỆ ĐỒ ÁN TỐT NGHIỆP\nKHÓA ${khoaListStr}`;
    const cellTitle = ws.getCell('A4');
    cellTitle.value = titleText;
    cellTitle.font = { name: 'Times New Roman', size: 12, bold: true };
    cellTitle.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    ws.getRow(4).height = khoaListStr.length > 75 ? 48 : 34;

    ws.mergeCells('A5:J5');
    const dotThangStr = meta.dotThang || '12';
    const namChamStr = meta.namCham || '2026';
    const cellSubTitle = ws.getCell('A5');
    cellSubTitle.value = `Thời gian bảo vệ: ngày .... tháng ${dotThangStr} năm ${namChamStr} tại Phòng ............. cơ sở .............................`;
    cellSubTitle.font = { name: 'Times New Roman', size: 12, bold: true, italic: true };
    cellSubTitle.alignment = { horizontal: 'center', vertical: 'middle' };
    ws.getRow(5).height = 20;

    // 4. HEADER BẢNG 10 CỘT CHUẨN (Dòng 8)
    const headers = [
        "HỘI\nĐỒNG", "MÃ SỐ\nGV", "HỌ VÀ TÊN", "ĐƠN VỊ\nCÔNG TÁC", "NGÀY\nBẢO VỆ", 
        "CHỨC DANH", "TÊN ĐỀ TÀI ĐỒ ÁN TỐT\nNGHIỆP", "MÃ SỐ SV", "HỌ VÀ TÊN", "LỚP"
    ];

    ws.getRow(8).height = 34;
    headers.forEach((h, idx) => {
        const cell = ws.getCell(8, idx + 1);
        cell.value = h;
        cell.font = { name: 'Times New Roman', size: 11, bold: true };
        cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFCCFFFF' } };
        cell.border = thinBorder;
    });

    // 5. ĐỔ DỮ LIỆU TỪNG HỘI ĐỒNG (CÂN CHỈNH TỰ ĐỘNG CHO CẢ N <= 3 VÀ N > 3 SINH VIÊN)
    let rowIdx = 9;
    const mediumBottomBorder = {
        top: { style: 'thin' },
        left: { style: 'thin' },
        bottom: { style: 'medium' },
        right: { style: 'thin' }
    };

    // Helper tính chiều cao tối thiểu cần thiết cho tên đề tài dài
    const calcTopicHeight = (topicStr) => {
        const text = String(topicStr || '').trim();
        if (!text) return 26;
        const estimatedLines = Math.max(1, Math.ceil(text.length / 35));
        return Math.max(26, estimatedLines * 16 + 8);
    };

    groups.forEach((hd, groupIndex) => {
        const gvMembers = [
            { role: 'Chủ tịch', name: hd.chuTich, id: hd.chuTichID, donVi: hd.chuTichDonVi },
            { role: 'Phản biện', name: hd.phanBien, id: hd.phanBienID, donVi: hd.phanBienDonVi },
            { role: 'Thư ký', name: hd.thuKy, id: hd.thuKyID, donVi: hd.thuKyDonVi }
        ];

        const svCount = hd.students.length;
        const totalRows = Math.max(3, svCount);
        const startR = rowIdx;
        const endR = startR + totalRows - 1;
        const isEvenGroup = groupIndex % 2 === 1;
        const zebraFill = isEvenGroup
            ? { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } }
            : null;

        // Khởi tạo chiều cao mặc định & kẻ khung toàn bộ khối Hội đồng
        for (let offset = 0; offset < totalRows; offset++) {
            const r = startR + offset;
            const isLastRowOfHD = (offset === totalRows - 1);
            ws.getRow(r).height = 26;

            for (let c = 1; c <= 10; c++) {
                const cell = ws.getCell(r, c);
                cell.border = isLastRowOfHD ? mediumBottomBorder : thinBorder;
                cell.font = { name: 'Times New Roman', size: 12 };
                if (zebraFill) cell.fill = zebraFill;
                if (c === 3 || c === 4 || c === 7 || c === 9) {
                    cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
                } else {
                    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
                }
            }
        }

        // A. Phân bổ & gộp ô 3 Giảng viên (chia đều totalRows dòng -> không bao giờ dư ô trống kể cả khi có > 3 SV)
        const baseGvSpan = Math.floor(totalRows / 3);
        const extraGvRows = totalRows % 3;
        let currGvRow = startR;

        gvMembers.forEach((gv, idx) => {
            const span = baseGvSpan + (idx < extraGvRows ? 1 : 0);
            const gStart = currGvRow;
            const gEnd = gStart + span - 1;

            ws.getCell(`B${gStart}`).value = gv.id || '';
            ws.getCell(`B${gStart}`).numFmt = '@';
            ws.getCell(`C${gStart}`).value = gv.name || '';
            ws.getCell(`D${gStart}`).value = gv.donVi || 'Đại học Duy Tân';
            ws.getCell(`F${gStart}`).value = gv.role;

            if (gEnd > gStart) {
                ['B', 'C', 'D', 'F'].forEach(col => {
                    ws.mergeCells(`${col}${gStart}:${col}${gEnd}`);
                });
            }
            // Giữ viền đáy đậm nếu khối GV chạm đáy Hội đồng
            if (gEnd === endR) {
                ['B', 'C', 'D', 'F'].forEach(col => {
                    ws.getCell(`${col}${gEnd}`).border = mediumBottomBorder;
                });
            }

            currGvRow = gEnd + 1;
        });

        // B. Phân bổ & gộp ô Sinh viên (tự động gộp nốt các dòng trống nếu svCount < 3, và tự giãn chiều cao nếu đề tài dài)
        if (svCount === 0) {
            ['G', 'H', 'I', 'J'].forEach(col => {
                ws.mergeCells(`${col}${startR}:${col}${endR}`);
                ws.getCell(`${col}${endR}`).border = mediumBottomBorder;
            });
        } else {
            const baseSvSpan = Math.floor(totalRows / svCount);
            const extraSvRows = totalRows % svCount;
            let currSvRow = startR;

            hd.students.forEach((sv, idx) => {
                const span = baseSvSpan + (idx < extraSvRows ? 1 : 0);
                const sStart = currSvRow;
                const sEnd = sStart + span - 1;

                ws.getCell(`G${sStart}`).value = sv.de_tai || '';
                ws.getCell(`H${sStart}`).value = sv.ma_sv || '';
                ws.getCell(`H${sStart}`).numFmt = '@';
                ws.getCell(`I${sStart}`).value = sv.ho_ten || '';
                ws.getCell(`J${sStart}`).value = sv.lop || '';

                if (sEnd > sStart) {
                    ['G', 'H', 'I', 'J'].forEach(col => {
                        ws.mergeCells(`${col}${sStart}:${col}${sEnd}`);
                    });
                }

                // Tính chiều cao cần thiết cho tên đề tài & chia đều cho các dòng thuộc SV này
                const neededHeight = calcTopicHeight(sv.de_tai);
                const perRowHeight = Math.max(26, Math.ceil(neededHeight / span));
                for (let r = sStart; r <= sEnd; r++) {
                    ws.getRow(r).height = Math.max(ws.getRow(r).height || 26, perRowHeight);
                }

                if (sEnd === endR) {
                    ['G', 'H', 'I', 'J'].forEach(col => {
                        ws.getCell(`${col}${sEnd}`).border = mediumBottomBorder;
                    });
                }

                currSvRow = sEnd + 1;
            });
        }

        // C. Merge Cột A (Số HỘI ĐỒNG) & Cột E (NGÀY BẢO VỆ) xuyên suốt cả khối Hội đồng
        ws.mergeCells(`A${startR}:A${endR}`);
        const cellA = ws.getCell(`A${startR}`);
        cellA.value = hd.finalNumber;
        cellA.font = { name: 'Times New Roman', size: 11, bold: true };
        cellA.alignment = { horizontal: 'center', vertical: 'middle' };
        ws.getCell(`A${endR}`).border = mediumBottomBorder;

        ws.mergeCells(`E${startR}:E${endR}`);
        const cellE = ws.getCell(`E${startR}`);
        cellE.value = hd.mergedTimeText;
        cellE.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
        ws.getCell(`E${endR}`).border = mediumBottomBorder;

        rowIdx += totalRows;
    });

    // 6. FOOTER CHỮ KÝ 3 CHỨC DANH
    rowIdx += 1;
    ws.mergeCells(`H${rowIdx}:J${rowIdx}`);
    const cellDate = ws.getCell(`H${rowIdx}`);
    cellDate.value = 'Đà Nẵng, ngày ..... tháng ..... năm .......';
    cellDate.font = { name: 'Times New Roman', size: 11, italic: true };
    cellDate.alignment = { horizontal: 'center', vertical: 'middle' };

    rowIdx += 1;
    ws.mergeCells(`A${rowIdx}:C${rowIdx}`);
    const cellSignLeft = ws.getCell(`A${rowIdx}`);
    cellSignLeft.value = 'TRƯỞNG KHOA';
    cellSignLeft.font = { name: 'Times New Roman', size: 11, bold: true };
    cellSignLeft.alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells(`D${rowIdx}:E${rowIdx}`);
    const cellSignBGH = ws.getCell(`D${rowIdx}`);
    cellSignBGH.value = 'BGH TRƯỜNG ĐÀO TẠO';
    cellSignBGH.font = { name: 'Times New Roman', size: 11, bold: true };
    cellSignBGH.alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells(`F${rowIdx}:G${rowIdx}`);
    const cellSignMid = ws.getCell(`F${rowIdx}`);
    cellSignMid.value = 'BAN THƯ KÝ';
    cellSignMid.font = { name: 'Times New Roman', size: 11, bold: true };
    cellSignMid.alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells(`H${rowIdx}:J${rowIdx}`);
    const cellSignRight = ws.getCell(`H${rowIdx}`);
    cellSignRight.value = 'CT. HỘI ĐỒNG THI & XÉT CNTN';
    cellSignRight.font = { name: 'Times New Roman', size: 11, bold: true };
    cellSignRight.alignment = { horizontal: 'center', vertical: 'middle' };

    // 7. ĐỘ RỘNG 10 CỘT
    ws.getColumn(1).width = 9;
    ws.getColumn(2).width = 13;
    ws.getColumn(3).width = 23;
    ws.getColumn(4).width = 22;
    ws.getColumn(5).width = 14;
    ws.getColumn(6).width = 14;
    ws.getColumn(7).width = 36;
    ws.getColumn(8).width = 14;
    ws.getColumn(9).width = 23;
    ws.getColumn(10).width = 13;

    return { workbook, renumberLogs };
}

// Xuất độc lập File 2: Danh sách Hội đồng đã lập (kèm thông báo gộp & đánh lại số)
export async function exportDSHoiDongExcel(exportData, meta = {}) {
    if (typeof ExcelJS === 'undefined') return alert("Thiếu thư viện ExcelJS!");
    const { workbook, renumberLogs } = await buildDSDBWorkbook(exportData, meta);
    const buffer = await workbook.xlsx.writeBuffer();
    saveAs(new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }), "Danh_Sach_Hoi_Dong_Da_Lap.xlsx");

    if (renumberLogs.length > 0) {
        alert(`✅ Đã xuất Danh sách Hội đồng!\n\n📋 THÔNG BÁO ĐÁNH LẠI SỐ & GỘP HỘI ĐỒNG:\n${renumberLogs.join('\n')}`);
    }
}

// Xuất độc lập File 3: Danh sách Phân công Phản biện Tốt nghiệp
export async function exportPhanBienExcel(exportData, meta = {}) {
    if (typeof ExcelJS === 'undefined') return alert("Thiếu thư viện ExcelJS!");
    const workbook = await buildPhanBienWorkbook(exportData, meta);
    const buffer = await workbook.xlsx.writeBuffer();
    saveAs(new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }), "Danh_Sach_Phan_Cong_Phan_Bien.xlsx");
}

// 3. WORKBOOK DANH SÁCH PHÂN CÔNG PHẢN BIỆN TỐT NGHIỆP
export async function buildPhanBienWorkbook(exportData, meta = {}) {
    const workbook = new ExcelJS.Workbook();
    const ws = workbook.addWorksheet("DS_Phan_Bien", { views: [{ showGridLines: true }] });

    const thinBorder = { top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' } };
    const DOTS = '..................................';
    const admCfg = window.appAdminConfig || {};
    const uniName = (admCfg.universityName || 'ĐẠI HỌC DUY TÂN').toUpperCase();

    // --- HEADER DÒNG 1 -> 5 ---
    ws.mergeCells('A1:C1');
    ws.getCell('A1').value = 'BỘ GIÁO DỤC VÀ ĐÀO TẠO';
    ws.getCell('A1').font = { name: 'Times New Roman', size: 11, bold: true };
    ws.getCell('A1').alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells('E1:H1');
    ws.getCell('E1').value = 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM';
    ws.getCell('E1').font = { name: 'Times New Roman', size: 11, bold: true };
    ws.getCell('E1').alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells('A2:C2');
    ws.getCell('A2').value = uniName;
    ws.getCell('A2').font = { name: 'Times New Roman', size: 11, bold: true, underline: true };
    ws.getCell('A2').alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells('E2:H2');
    ws.getCell('E2').value = 'Độc lập - Tự do - Hạnh phúc';
    ws.getCell('E2').font = { name: 'Times New Roman', size: 11, bold: true, underline: true };
    ws.getCell('E2').alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells('C3:H3');
    ws.getCell('C3').value = 'DANH SÁCH PHÂN CÔNG PHẢN BIỆN TỐT NGHIỆP';
    ws.getCell('C3').font = { name: 'Times New Roman', size: 12, bold: true };
    ws.getCell('C3').alignment = { horizontal: 'center', vertical: 'middle' };

    // Gom tất cả ngành từ meta.nganh hoặc từ danh sách sinh viên, liệt kê xuống dòng & tự giãn chiều cao dòng 4
    let pbNganhLines = normalizeMultiNganhLines(meta.nganh, '');
    if (pbNganhLines.length === 0) {
        const seenNg = new Set();
        exportData.forEach(s => {
            normalizeMultiNganhLines(s.nganh, '').forEach(ng => {
                const k = ng.toLowerCase();
                if (!seenNg.has(k)) {
                    seenNg.add(k);
                    pbNganhLines.push(ng);
                }
            });
        });
    }
    if (pbNganhLines.length === 0) pbNganhLines = [DOTS];

    const pbNganhUpperLines = pbNganhLines.map(s => s.toUpperCase());
    const pbNganhText = pbNganhUpperLines.length === 1
        ? `NGÀNH: ${pbNganhUpperLines[0]}`
        : `NGÀNH:\n${pbNganhUpperLines.join('\n')}`;

    ws.mergeCells('C4:H4');
    const cellNganhPB = ws.getCell('C4');
    cellNganhPB.value = pbNganhText;
    cellNganhPB.font = { name: 'Times New Roman', size: 12, bold: true };
    cellNganhPB.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    ws.getRow(4).height = calcNganhRowHeight(
        pbNganhUpperLines.length > 1 ? ['NGÀNH:', ...pbNganhUpperLines] : pbNganhUpperLines,
        22,
        18,
        55
    );

    const soQD = (meta.soQD || '').trim() || DOTS;
    const ngayKy = formatDateDDMMYYYY(meta.ngayKyQD) || DOTS;
    ws.mergeCells('B5:H5');
    ws.getCell('B5').value = `(Ban hành kèm theo Quyết định số : ${soQD} ngày ${ngayKy} của Giám đốc ${uniName})`;
    ws.getCell('B5').font = { name: 'Times New Roman', size: 11, italic: true };
    ws.getCell('B5').alignment = { horizontal: 'center', vertical: 'middle' };

    // --- HEADER BẢNG (DÒNG 7 - MERGE C7:D7 CHO HỌ VÀ TÊN) ---
    ws.getRow(7).height = 28;
    ws.getCell('A7').value = 'STT';
    ws.getCell('B7').value = 'MSSV';
    ws.mergeCells('C7:D7');
    ws.getCell('C7').value = 'HỌ VÀ TÊN';
    ws.getCell('E7').value = 'LỚP';
    ws.getCell('F7').value = 'TÊN ĐỀ TÀI';
    ws.getCell('G7').value = 'GV PHẢN BIỆN';
    ws.getCell('H7').value = 'GHI CHÚ';

    for (let c = 1; c <= 8; c++) {
        const cell = ws.getCell(7, c);
        cell.font = { name: 'Times New Roman', size: 11, bold: true };
        cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
        cell.border = thinBorder;
    }

    // --- ĐỔ DỮ LIỆU SINH VIÊN & GV PHẢN BIỆN (BẮT ĐẦU TỪ DÒNG 8) ---
    let rowIdx = 8;
    exportData.forEach((sv, idx) => {
        const r = rowIdx;
        ws.getRow(r).height = 34;

        const fullName = (sv.ho_ten || '').trim();
        const nameParts = fullName.split(/\s+/);
        const firstName = nameParts.length > 1 ? nameParts.pop() : fullName;
        const lastName = nameParts.length > 0 ? nameParts.join(' ') : '';

        ws.getCell(`A${r}`).value = idx + 1;
        ws.getCell(`B${r}`).value = sv.ma_sv || '';
        ws.getCell(`C${r}`).value = lastName;
        ws.getCell(`D${r}`).value = firstName;
        ws.getCell(`E${r}`).value = sv.lop || '';
        ws.getCell(`F${r}`).value = sv.de_tai || '';
        ws.getCell(`G${r}`).value = sv.phan_bien || '';
        ws.getCell(`H${r}`).value = '';

        for (let c = 1; c <= 8; c++) {
            const cell = ws.getCell(r, c);
            cell.font = { name: 'Times New Roman', size: 11 };

            cell.border = {
                top: { style: 'thin' },
                bottom: { style: 'thin' },
                left: c === 4 ? undefined : { style: 'thin' },
                right: c === 3 ? undefined : { style: 'thin' }
            };

            if (c === 3 || c === 4 || c === 6 || c === 7) {
                cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
            } else {
                cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
            }
        }
        rowIdx++;
    });

    // --- FOOTER CHỮ KÝ 4 CHỨC DANH ---
    const footerRow = rowIdx;
    ws.getRow(footerRow).height = 28;

    ws.mergeCells(`A${footerRow}:C${footerRow}`);
    ws.getCell(`A${footerRow}`).value = 'TRƯỞNG KHOA';
    ws.getCell(`A${footerRow}`).font = { name: 'Times New Roman', size: 11, bold: true };
    ws.getCell(`A${footerRow}`).alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells(`D${footerRow}:F${footerRow}`);
    ws.getCell(`D${footerRow}`).value = 'BGH TRƯỜNG ĐÀO TẠO';
    ws.getCell(`D${footerRow}`).font = { name: 'Times New Roman', size: 11, bold: true };
    ws.getCell(`D${footerRow}`).alignment = { horizontal: 'center', vertical: 'middle' };

    ws.getCell(`G${footerRow}`).value = 'BAN ĐÀO TẠO';
    ws.getCell(`G${footerRow}`).font = { name: 'Times New Roman', size: 11, bold: true };
    ws.getCell(`G${footerRow}`).alignment = { horizontal: 'center', vertical: 'middle' };

    ws.getCell(`H${footerRow}`).value = 'GIÁM ĐỐC';
    ws.getCell(`H${footerRow}`).font = { name: 'Times New Roman', size: 11, bold: true };
    ws.getCell(`H${footerRow}`).alignment = { horizontal: 'center', vertical: 'middle' };

    ws.getColumn(1).width = 6;
    ws.getColumn(2).width = 16;
    ws.getColumn(3).width = 18;
    ws.getColumn(4).width = 10;
    ws.getColumn(5).width = 11;
    ws.getColumn(6).width = 45;
    ws.getColumn(7).width = 24;
    ws.getColumn(8).width = 14;

    return workbook;
}
