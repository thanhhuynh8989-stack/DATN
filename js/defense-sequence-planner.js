// js/defense-sequence-planner.js
// Tool độc lập lập Trình tự báo cáo ĐATN:
// - Không ghi đè hay chỉnh sửa dữ liệu của hệ thống xuất DS Hội đồng.
// - Khung giờ chuẩn: Sáng 07:00 (≤ 8 SV), Chiều 13:00 (≤ 8 SV), Tối 17:30 (≤ 6 SV), Tổng ngày ≤ 22 SV.
// - Thời lượng mỗi SV: tối thiểu 30 phút (tự động cộng nối tiếp giờ bắt đầu từng Hội đồng).
// - Tuân thủ cứng Ngày và Buổi (hoặc Giờ cụ thể) đã có sẵn.
// - Tối ưu hóa giảm tối đa số lượt chuyển địa điểm của thành viên Hội đồng & xuất Excel Trình tự báo cáo.

const SESSION_RULES = {
    SANG:  { code: 'SANG',  label: 'Sáng',  startMins: 7 * 60,       endMins: 11 * 60 + 30, maxSV: 8, order: 1 },
    CHIEU: { code: 'CHIEU', label: 'Chiều', startMins: 13 * 60,      endMins: 17 * 60 + 30, maxSV: 8, order: 2 },
    TOI:   { code: 'TOI',   label: 'Tối',   startMins: 17 * 60 + 30, endMins: 21 * 60,      maxSV: 6, order: 3 }
};

const MAX_SV_PER_DAY = 22;
const MINS_PER_SV = 30;

function escapeHtml(str) {
    return String(str ?? '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
}

function minsToHHMM(totalMins) {
    const hh = Math.floor(totalMins / 60);
    const mm = totalMins % 60;
    return `${String(hh).padStart(2, '0')}:${String(mm).padStart(2, '0')}`;
}

function parseTimeRange(rawTime) {
    const str = String(rawTime || '').trim();
    if (!str || str === '--:--') return null;
    const parts = str.split(/[-–]/).map(s => s.trim()).filter(Boolean);
    const parseOne = (t) => {
        const m = t.match(/(\d{1,2})\s*[:hH]\s*(\d{1,2})?/);
        if (!m) return null;
        const hh = parseInt(m[1], 10);
        const mm = parseInt(m[2] || '0', 10);
        if (isNaN(hh) || isNaN(mm) || hh < 0 || hh > 23 || mm < 0 || mm > 59) return null;
        return hh * 60 + mm;
    };
    const start = parseOne(parts[0]);
    if (start === null) return null;
    const end = parts[1] ? parseOne(parts[1]) : null;
    return { startMins: start, endMins: end, raw: str };
}

function detectSessionFromMinutes(mins) {
    if (mins === null || mins === undefined) return null;
    if (mins < 12 * 60) return 'SANG';
    if (mins < (17 * 60 + 30)) return 'CHIEU';
    return 'TOI';
}

function detectSessionFromText(rawText) {
    const s = String(rawText || '')
        .toLowerCase()
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '')
        .replace(/đ/g, 'd');
    if (!s) return null;
    if (/\bsang\b/.test(s)) return 'SANG';
    if (/\bchieu\b/.test(s)) return 'CHIEU';
    if (/\btoi\b/.test(s)) return 'TOI';
    return null;
}

function normalizeDateVN(rawVal) {
    if (rawVal === null || rawVal === undefined || rawVal === '') return '';
    if (typeof rawVal === 'number' && rawVal > 20000 && rawVal < 80000) {
        const utcDays = Math.floor(rawVal - 25569);
        const d = new Date(utcDays * 86400 * 1000);
        const dd = String(d.getUTCDate()).padStart(2, '0');
        const mm = String(d.getUTCMonth() + 1).padStart(2, '0');
        const yyyy = d.getUTCFullYear();
        return `${dd}/${mm}/${yyyy}`;
    }
    const s = String(rawVal).trim();
    const iso = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
    if (iso) return `${iso[3].padStart(2, '0')}/${iso[2].padStart(2, '0')}/${iso[1]}`;
    const vn = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/);
    if (vn) return `${vn[1].padStart(2, '0')}/${vn[2].padStart(2, '0')}/${vn[3]}`;
    return s;
}

function dateSortKey(dateVN) {
    const p = String(dateVN || '').split('/');
    if (p.length !== 3) return '99999999';
    return `${p[2]}${p[1].padStart(2, '0')}${p[0].padStart(2, '0')}`;
}

function cleanPlaceholder(val) {
    const s = String(val || '').trim();
    if (!s || /^--\s*chọn/i.test(s) || /^phòng\s*\(/i.test(s)) return '';
    return s;
}

/**
 * Gộp Phòng và Cơ sở thành 1 chuỗi Địa điểm duy nhất
 */
export function mergePlaceString(phong, coSo) {
    const p = cleanPlaceholder(phong);
    const c = cleanPlaceholder(coSo);
    if (p && c) {
        if (c.toLowerCase().includes(p.toLowerCase())) return c;
        if (p.toLowerCase().includes(c.toLowerCase())) return p;
        const pPrefix = /^(phòng|p\.|p\s)/i.test(p) ? p : `Phòng ${p}`;
        return `${pPrefix} - ${c}`;
    }
    if (p) return /^(phòng|p\.|p\s)/i.test(p) ? p : `Phòng ${p}`;
    return c;
}

/**
 * Đọc dữ liệu Hội đồng từ File Excel phân công tổng hợp (không ảnh hưởng hệ thống chính)
 */
export async function parseHoidongsFromExcelFile(file) {
    if (typeof XLSX === 'undefined') {
        throw new Error('Thiếu thư viện XLSX (SheetJS) để đọc file Excel!');
    }
    const arrayBuffer = await file.arrayBuffer();
    const wb = XLSX.read(arrayBuffer, { type: 'array' });
    const firstSheet = wb.Sheets[wb.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(firstSheet, { header: 1, defval: '' });

    const normHeader = (s) => String(s || '')
        .toLowerCase()
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '')
        .replace(/đ/g, 'd')
        .replace(/[^a-z0-9]/g, '');

    let headerRowIdx = -1;
    let colMap = {};

    for (let r = 0; r < Math.min(rows.length, 20); r++) {
        const mapped = {};
        rows[r].forEach((cell, cIdx) => {
            const h = normHeader(cell);
            if (!h) return;
            if ((h.includes('hoidong') || h === 'hd' || h === 'sohd') && mapped.soHD === undefined) mapped.soHD = cIdx;
            else if ((h.includes('mssv') || h.includes('masv') || h.includes('masinhvien')) && mapped.maSV === undefined) mapped.maSV = cIdx;
            else if ((h.includes('hotensv') || h.includes('tensinhvien') || h === 'sinhvien' || h === 'hoten') && mapped.hoTenSV === undefined) mapped.hoTenSV = cIdx;
            else if (h === 'lop' && mapped.lop === undefined) mapped.lop = cIdx;
            else if (h.includes('detai') && mapped.deTai === undefined) mapped.deTai = cIdx;
            else if (h.includes('chutich') && mapped.ct === undefined) mapped.ct = cIdx;
            else if (h.includes('phanbien') && mapped.pb === undefined) mapped.pb = cIdx;
            else if (h.includes('thuky') && mapped.tk === undefined) mapped.tk = cIdx;
            else if ((h.includes('ngay') || h.includes('ngaybv')) && mapped.ngay === undefined) mapped.ngay = cIdx;
            else if (h.includes('buoi') && mapped.buoi === undefined) mapped.buoi = cIdx;
            else if ((h === 'gio' || h.includes('giobv') || h.includes('thoigian')) && mapped.gio === undefined) mapped.gio = cIdx;
            else if ((h.includes('phong') || h.includes('diadiem')) && mapped.phong === undefined) mapped.phong = cIdx;
            else if ((h.includes('coso') || h.includes('diadiem')) && mapped.coSo === undefined && mapped.phong !== cIdx) mapped.coSo = cIdx;
        });
        if (mapped.soHD !== undefined && (mapped.ct !== undefined || mapped.pb !== undefined || mapped.tk !== undefined)) {
            headerRowIdx = r;
            colMap = mapped;
            break;
        }
    }

    if (headerRowIdx === -1) {
        throw new Error('Không nhận diện được dòng tiêu đề (cần có cột Hội đồng, Chủ tịch/Phản biện/Thư ký).');
    }

    const hdMap = new Map();
    let lastSoHD = '';
    let lastCT = '', lastPB = '', lastTK = '';
    let lastNgay = '', lastBuoi = '', lastGio = '', lastPhong = '', lastCoSo = '';

    for (let r = headerRowIdx + 1; r < rows.length; r++) {
        const row = rows[r];
        if (!row || row.every(c => String(c || '').trim() === '')) continue;

        const rawHD = String(row[colMap.soHD] ?? '').trim();
        const rawCT = colMap.ct !== undefined ? String(row[colMap.ct] ?? '').trim() : '';
        const rawPB = colMap.pb !== undefined ? String(row[colMap.pb] ?? '').trim() : '';
        const rawTK = colMap.tk !== undefined ? String(row[colMap.tk] ?? '').trim() : '';
        const rawNgay = colMap.ngay !== undefined ? row[colMap.ngay] : '';
        const rawBuoi = colMap.buoi !== undefined ? String(row[colMap.buoi] ?? '').trim() : '';
        const rawGio = colMap.gio !== undefined ? String(row[colMap.gio] ?? '').trim() : '';
        const rawPhong = colMap.phong !== undefined ? String(row[colMap.phong] ?? '').trim() : '';
        const rawCoSo = colMap.coSo !== undefined ? String(row[colMap.coSo] ?? '').trim() : '';

        const maSV = colMap.maSV !== undefined ? String(row[colMap.maSV] ?? '').trim() : '';
        const hoTenSV = colMap.hoTenSV !== undefined ? String(row[colMap.hoTenSV] ?? '').trim() : '';
        const lop = colMap.lop !== undefined ? String(row[colMap.lop] ?? '').trim() : '';
        const deTai = colMap.deTai !== undefined ? String(row[colMap.deTai] ?? '').trim() : '';

        if (!rawHD && !maSV && !hoTenSV) continue;

        if (rawHD) {
            lastSoHD = rawHD;
            lastCT = rawCT;
            lastPB = rawPB;
            lastTK = rawTK;
            lastNgay = normalizeDateVN(rawNgay);
            lastBuoi = rawBuoi;
            lastGio = rawGio;
            lastPhong = rawPhong;
            lastCoSo = rawCoSo;
        } else {
            if (rawCT) lastCT = rawCT;
            if (rawPB) lastPB = rawPB;
            if (rawTK) lastTK = rawTK;
            if (rawNgay) lastNgay = normalizeDateVN(rawNgay);
            if (rawBuoi) lastBuoi = rawBuoi;
            if (rawGio) lastGio = rawGio;
            if (rawPhong) lastPhong = rawPhong;
            if (rawCoSo) lastCoSo = rawCoSo;
        }

        const hdTitle = /^hội\s*đồng/i.test(lastSoHD) ? lastSoHD : `Hội Đồng ${lastSoHD}`;
        const groupKey = `${hdTitle}__${lastNgay}__${lastBuoi}__${lastGio}__${lastCT}|${lastPB}|${lastTK}`;

        if (!hdMap.has(groupKey)) {
            const parsedTime = parseTimeRange(lastGio);
            const lockedSession =
                detectSessionFromText(lastBuoi) ||
                (parsedTime ? detectSessionFromMinutes(parsedTime.startMins) : null) ||
                detectSessionFromText(lastGio) ||
                detectSessionFromText(hdTitle);

            hdMap.set(groupKey, {
                soHD: hdTitle,
                chuTich: lastCT,
                phanBien: lastPB,
                thuKy: lastTK,
                lockedDate: lastNgay,
                lockedSession,
                parsedTime,
                mergedPlace: mergePlaceString(lastPhong, lastCoSo),
                students: []
            });
        }

        const hdObj = hdMap.get(groupKey);
        if (maSV || hoTenSV) {
            const svKey = (maSV || hoTenSV).toUpperCase();
            if (!hdObj.students.some(s => s.key === svKey)) {
                hdObj.students.push({
                    key: svKey,
                    maSV,
                    hoTenSV,
                    lop,
                    deTai
                });
            }
        }
    }

    return Array.from(hdMap.values()).map((hd, idx) => {
        const teachers = [
            hd.chuTich ? { role: 'Chủ tịch', name: hd.chuTich, key: hd.chuTich.toUpperCase() } : null,
            hd.phanBien ? { role: 'Phản biện', name: hd.phanBien, key: hd.phanBien.toUpperCase() } : null,
            hd.thuKy ? { role: 'Thư ký', name: hd.thuKy, key: hd.thuKy.toUpperCase() } : null
        ].filter(Boolean);

        const svCount = hd.students.length;
        return {
            index: idx,
            ...hd,
            teachers,
            svCount,
            durationMins: Math.max(MINS_PER_SV, svCount * MINS_PER_SV)
        };
    });
}

/**
 * Thuật toán xếp lịch trình tự báo cáo:
 * - Tuân thủ cứng Ngày và Buổi đã có sẵn.
 * - Sáng 07:00 (≤ 8 SV), Chiều 13:00 (≤ 8 SV), Tối 17:30 (≤ 6 SV), Ngày ≤ 22 SV.
 * - Mỗi SV tối thiểu 30 phút (nối tiếp giờ bắt đầu trong cùng phòng).
 * - Tối ưu hóa số lượt di chuyển phòng của thành viên HĐ ít nhất có thể.
 */
export function generateOptimalReportSequence(rawHoidongs, {
    candidateDates = [],
    candidatePlaces = [],
    reoptimizeUnlockedTimeAndPlace = false
} = {}) {
    if (!Array.isArray(rawHoidongs) || rawHoidongs.length === 0) {
        return { ok: false, message: 'Không có dữ liệu Hội đồng để lập trình tự báo cáo!' };
    }

    const hoidongs = rawHoidongs.map(h => ({ ...h }));

    // Tập hợp Ngày bảo vệ (luôn giữ toàn bộ Ngày đã có sẵn của các HĐ + Ngày người dùng nhập thêm)
    const dateSet = new Set(candidateDates.map(normalizeDateVN).filter(Boolean));
    hoidongs.forEach(h => {
        if (h.lockedDate) dateSet.add(h.lockedDate);
    });
    const allDates = Array.from(dateSet).sort((a, b) => dateSortKey(a).localeCompare(dateSortKey(b)));
    if (allDates.length === 0) {
        return { ok: false, message: 'Vui lòng nhập ít nhất 1 Ngày bảo vệ (VD: 19/12/2026)!' };
    }

    // Tập hợp Địa điểm (Phòng + Cơ sở gộp)
    const placeSet = new Set(candidatePlaces.map(s => s.trim()).filter(Boolean));
    hoidongs.forEach(h => {
        if (h.mergedPlace) placeSet.add(h.mergedPlace);
    });
    const allPlaces = Array.from(placeSet);
    if (allPlaces.length === 0) {
        return { ok: false, message: 'Vui lòng nhập ít nhất 1 Địa điểm / Phòng thi!' };
    }

    // Đếm mức độ tham gia nhiều HĐ của từng GV để ưu tiên xếp các HĐ "đầu mối" trước
    const teacherFreq = new Map();
    hoidongs.forEach(h => {
        h.teachers.forEach(t => teacherFreq.set(t.key, (teacherFreq.get(t.key) || 0) + 1));
    });

    const scheduled = [];
    const unscheduled = [];

    // 1. Giữ nguyên các HĐ đã chốt đủ Ngày + Giờ cụ thể + Địa điểm (nếu không bật chế độ tối ưu lại)
    const pending = [];
    hoidongs.forEach(hd => {
        const isFullyLocked = Boolean(
            hd.lockedDate &&
            hd.parsedTime &&
            hd.mergedPlace &&
            !reoptimizeUnlockedTimeAndPlace
        );
        if (isFullyLocked) {
            const sCode = hd.lockedSession || detectSessionFromMinutes(hd.parsedTime.startMins) || 'SANG';
            const endMins = (hd.parsedTime.endMins && hd.parsedTime.endMins > hd.parsedTime.startMins)
                ? hd.parsedTime.endMins
                : hd.parsedTime.startMins + hd.durationMins;
            scheduled.push({
                hd,
                dateVN: hd.lockedDate,
                sessionCode: sCode,
                startMins: hd.parsedTime.startMins,
                endMins,
                place: hd.mergedPlace,
                statusNote: 'Giữ nguyên lịch đã chốt'
            });
        } else {
            pending.push(hd);
        }
    });

    // 2. Sắp xếp ưu tiên các HĐ cần xếp: Đã có Ngày + Buổi -> Đã có Ngày -> Có GV tham gia nhiều HĐ nhất
    pending.sort((a, b) => {
        const lockA = (a.lockedDate ? 10 : 0) + (a.lockedSession ? 5 : 0) + (a.parsedTime ? 3 : 0);
        const lockB = (b.lockedDate ? 10 : 0) + (b.lockedSession ? 5 : 0) + (b.parsedTime ? 3 : 0);
        if (lockA !== lockB) return lockB - lockA;

        const freqA = a.teachers.reduce((sum, t) => sum + (teacherFreq.get(t.key) || 0), 0);
        const freqB = b.teachers.reduce((sum, t) => sum + (teacherFreq.get(t.key) || 0), 0);
        if (freqA !== freqB) return freqB - freqA;

        return b.svCount - a.svCount;
    });

    const isOverlap = (s1, e1, s2, e2) => Math.max(s1, s2) < Math.min(e1, e2);

    const evaluateCandidate = (hd, dateVN, sessionCode, place) => {
        const rule = SESSION_RULES[sessionCode];
        if (!rule) return null;

        // Ràng buộc 1: Định mức số SV của từng GV trong Buổi và trong Ngày
        for (const t of hd.teachers) {
            let svSession = 0;
            let svDay = 0;
            scheduled.forEach(item => {
                if (item.dateVN !== dateVN) return;
                if (!item.hd.teachers.some(x => x.key === t.key)) return;
                svDay += item.hd.svCount;
                if (item.sessionCode === sessionCode) svSession += item.hd.svCount;
            });
            if (svSession + hd.svCount > rule.maxSV) return null;
            if (svDay + hd.svCount > MAX_SV_PER_DAY) return null;
        }

        // Ràng buộc 2: Tìm khung giờ trống tại (dateVN, sessionCode, place) với tối thiểu 30p/SV
        const roomBookings = scheduled
            .filter(item => item.dateVN === dateVN && item.sessionCode === sessionCode && item.place === place)
            .sort((a, b) => a.startMins - b.startMins);

        let startMins = null;
        let endMins = null;

        if (hd.parsedTime && !reoptimizeUnlockedTimeAndPlace) {
            const fStart = hd.parsedTime.startMins;
            const fEnd = (hd.parsedTime.endMins && hd.parsedTime.endMins > fStart)
                ? hd.parsedTime.endMins
                : fStart + hd.durationMins;
            if (roomBookings.some(b => isOverlap(fStart, fEnd, b.startMins, b.endMins))) return null;
            startMins = fStart;
            endMins = fEnd;
        } else {
            let cursor = rule.startMins;
            for (const b of roomBookings) {
                if (cursor + hd.durationMins <= b.startMins) break;
                cursor = Math.max(cursor, b.endMins);
            }
            if (cursor + hd.durationMins > rule.endMins) return null;
            startMins = cursor;
            endMins = cursor + hd.durationMins;
        }

        // Ràng buộc 3: Không trùng giờ của bất kỳ thành viên HĐ nào ở phòng khác
        for (const t of hd.teachers) {
            const busy = scheduled.some(item =>
                item.dateVN === dateVN &&
                item.hd.teachers.some(x => x.key === t.key) &&
                isOverlap(startMins, endMins, item.startMins, item.endMins)
            );
            if (busy) return null;
        }

        // Hàm mục tiêu tối ưu di chuyển (Điểm phạt càng thấp càng ưu tiên):
        let penalty = 0;
        hd.teachers.forEach(t => {
            const sameDay = scheduled.filter(item =>
                item.dateVN === dateVN && item.hd.teachers.some(x => x.key === t.key)
            );
            if (sameDay.length > 0) {
                if (sameDay.some(item => item.place === place)) {
                    // Cùng ngày & ngồi nguyên tại 1 phòng -> 0 lượt di chuyển!
                    penalty -= 120;
                } else {
                    // Cùng ngày nhưng ở phòng liền kề
                    penalty -= 35;
                }
            } else {
                // Mở thêm ngày đi chấm mới cho GV này
                penalty += 25;
            }
        });

        penalty += allDates.indexOf(dateVN) * 4;
        penalty += rule.order * 2;
        if (roomBookings.length === 0) penalty += 8;

        return {
            hd,
            dateVN,
            sessionCode,
            startMins,
            endMins,
            place,
            penalty,
            statusNote: hd.lockedDate
                ? (hd.lockedSession ? 'Tuân thủ Ngày & Buổi đã có' : 'Tuân thủ Ngày đã có')
                : 'Tự động tối ưu lịch'
        };
    };

    pending.forEach(hd => {
        // Tuân thủ cứng Ngày và Buổi đã có (nếu có)
        const allowedDates = hd.lockedDate ? [hd.lockedDate] : allDates;
        const allowedSessions = hd.lockedSession ? [hd.lockedSession] : ['SANG', 'CHIEU', 'TOI'];
        const allowedPlaces = (hd.mergedPlace && !reoptimizeUnlockedTimeAndPlace)
            ? [hd.mergedPlace]
            : allPlaces;

        let best = null;
        for (const d of allowedDates) {
            for (const sCode of allowedSessions) {
                for (const p of allowedPlaces) {
                    const cand = evaluateCandidate(hd, d, sCode, p);
                    if (cand && (!best || cand.penalty < best.penalty)) {
                        best = cand;
                    }
                }
            }
        }

        if (best) scheduled.push(best);
        else unscheduled.push(hd);
    });

    // Sắp xếp Trình tự báo cáo chuẩn: Ngày tăng dần -> Buổi (Sáng/Chiều/Tối) -> Địa điểm -> Giờ bắt đầu
    scheduled.sort((a, b) => {
        const dDiff = dateSortKey(a.dateVN).localeCompare(dateSortKey(b.dateVN));
        if (dDiff !== 0) return dDiff;
        const sDiff = SESSION_RULES[a.sessionCode].order - SESSION_RULES[b.sessionCode].order;
        if (sDiff !== 0) return sDiff;
        const pDiff = a.place.localeCompare(b.place, 'vi', { numeric: true });
        if (pDiff !== 0) return pDiff;
        return a.startMins - b.startMins;
    });

    // Thống kê số lượt di chuyển của thành viên HĐ
    const teacherDayTimeline = new Map();
    scheduled.forEach(item => {
        item.hd.teachers.forEach(t => {
            const k = `${t.key}__${item.dateVN}`;
            if (!teacherDayTimeline.has(k)) teacherDayTimeline.set(k, []);
            teacherDayTimeline.get(k).push({
                startMins: item.startMins,
                place: item.place,
                soHD: item.hd.soHD,
                name: t.name,
                dateVN: item.dateVN
            });
        });
    });

    let staySameRoomCount = 0;
    let roomSwitchCount = 0;
    const switchDetails = [];

    teacherDayTimeline.forEach(list => {
        if (list.length < 2) return;
        list.sort((a, b) => a.startMins - b.startMins);
        for (let i = 1; i < list.length; i++) {
            if (list[i].place === list[i - 1].place) {
                staySameRoomCount++;
            } else {
                roomSwitchCount++;
                switchDetails.push(
                    `• ${list[i].name} (${list[i].dateVN}): ${list[i - 1].place} (${list[i - 1].soHD}) → ${list[i].place} (${list[i].soHD})`
                );
            }
        }
    });

    return {
        ok: true,
        scheduled,
        unscheduled,
        staySameRoomCount,
        roomSwitchCount,
        switchDetails
    };
}

/**
 * Xuất độc lập File Excel: TRÌNH TỰ BÁO CÁO ĐỒ ÁN TỐT NGHIỆP (Trinh_Tu_Bao_Cao_DATN.xlsx)
 * Có 2 Sheet:
 *  - Sheet 1 ("Trinh_Tu_Hoi_Dong"): Lịch trình từng Hội đồng theo Ngày, Buổi, Khung giờ, Địa điểm (gộp Phòng + Cơ sở)
 *  - Sheet 2 ("Trinh_Tu_Chi_Tiet_SV"): Khung giờ dự kiến từng Sinh viên (mỗi SV 30 phút) để dán bảng thông báo
 */
export async function exportReportSequenceExcel(scheduledList = [], meta = {}) {
    if (typeof ExcelJS === 'undefined') {
        alert('Thiếu thư viện ExcelJS!');
        return;
    }
    if (!Array.isArray(scheduledList) || scheduledList.length === 0) {
        alert('Chưa có dữ liệu trình tự báo cáo để xuất Excel!');
        return;
    }

    const workbook = new ExcelJS.Workbook();
    const thinBorder = { top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' } };

    // =========================================================================
    // SHEET 1: TRÌNH TỰ BÁO CÁO THEO HỘI ĐỒNG
    // =========================================================================
    const ws1 = workbook.addWorksheet('Trinh_Tu_Hoi_Dong', { views: [{ showGridLines: true }] });

    ws1.mergeCells('A1:I1');
    ws1.getCell('A1').value = 'TRÌNH TỰ BÁO CÁO BẢO VỆ ĐỒ ÁN TỐT NGHIỆP (THEO HỘI ĐỒNG)';
    ws1.getCell('A1').font = { name: 'Times New Roman', size: 14, bold: true };
    ws1.getCell('A1').alignment = { horizontal: 'center', vertical: 'middle' };
    ws1.getRow(1).height = 28;

    ws1.mergeCells('A2:I2');
    ws1.getCell('A2').value = meta.subtitle || 'Sắp xếp tối ưu theo Ngày, Buổi (Sáng 07:00 | Chiều 13:00 | Tối 17:30) và Địa điểm';
    ws1.getCell('A2').font = { name: 'Times New Roman', size: 11, italic: true };
    ws1.getCell('A2').alignment = { horizontal: 'center', vertical: 'middle' };
    ws1.getRow(2).height = 20;

    const headers1 = [
        'STT', 'NGÀY BÁO CÁO', 'BUỔI', 'KHUNG GIỜ DỰ KIẾN',
        'ĐỊA ĐIỂM (PHÒNG / CƠ SỞ)', 'HỘI ĐỒNG', 'SỐ SV',
        'THÀNH VIÊN HỘI ĐỒNG (CT / PB / TK)', 'GHI CHÚ LỊCH'
    ];
    ws1.getRow(4).height = 30;
    headers1.forEach((h, idx) => {
        const cell = ws1.getCell(4, idx + 1);
        cell.value = h;
        cell.font = { name: 'Times New Roman', size: 11, bold: true };
        cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9E1F2' } };
        cell.border = thinBorder;
    });

    let r1 = 5;
    scheduledList.forEach((item, idx) => {
        const sLabel = SESSION_RULES[item.sessionCode]?.label || '';
        const timeRangeStr = `${minsToHHMM(item.startMins)} - ${minsToHHMM(item.endMins)}`;
        const membersText = [
            item.hd.chuTich ? `CT: ${item.hd.chuTich}` : '',
            item.hd.phanBien ? `PB: ${item.hd.phanBien}` : '',
            item.hd.thuKy ? `TK: ${item.hd.thuKy}` : ''
        ].filter(Boolean).join('\n');

        const row = ws1.getRow(r1);
        row.height = 46;
        const vals = [
            idx + 1,
            item.dateVN,
            sLabel,
            timeRangeStr,
            item.place,
            item.hd.soHD,
            item.hd.svCount,
            membersText,
            item.statusNote || ''
        ];

        vals.forEach((v, cIdx) => {
            const cell = row.getCell(cIdx + 1);
            cell.value = v;
            cell.font = { name: 'Times New Roman', size: 11, bold: cIdx === 5 };
            cell.border = thinBorder;
            cell.alignment = {
                horizontal: (cIdx === 4 || cIdx === 7 || cIdx === 8) ? 'left' : 'center',
                vertical: 'middle',
                wrapText: true
            };
        });
        r1++;
    });

    ws1.getColumn(1).width = 6;
    ws1.getColumn(2).width = 14;
    ws1.getColumn(3).width = 10;
    ws1.getColumn(4).width = 18;
    ws1.getColumn(5).width = 30;
    ws1.getColumn(6).width = 16;
    ws1.getColumn(7).width = 9;
    ws1.getColumn(8).width = 36;
    ws1.getColumn(9).width = 24;

    // =========================================================================
    // SHEET 2: TRÌNH TỰ BÁO CÁO CHI TIẾT TỪNG SINH VIÊN (30 PHÚT / SV)
    // =========================================================================
    const ws2 = workbook.addWorksheet('Trinh_Tu_Chi_Tiet_SV', { views: [{ showGridLines: true }] });

    ws2.mergeCells('A1:I1');
    ws2.getCell('A1').value = 'LỊCH TRÌNH BÁO CÁO CHI TIẾT THEO TỪNG SINH VIÊN (30 PHÚT / SINH VIÊN)';
    ws2.getCell('A1').font = { name: 'Times New Roman', size: 14, bold: true };
    ws2.getCell('A1').alignment = { horizontal: 'center', vertical: 'middle' };
    ws2.getRow(1).height = 28;

    const headers2 = [
        'STT', 'NGÀY', 'BUỔI', 'GIỜ BÁO CÁO', 'ĐỊA ĐIỂM (PHÒNG / CƠ SỞ)',
        'HỘI ĐỒNG', 'MSSV', 'HỌ VÀ TÊN SINH VIÊN', 'LỚP'
    ];
    ws2.getRow(3).height = 28;
    headers2.forEach((h, idx) => {
        const cell = ws2.getCell(3, idx + 1);
        cell.value = h;
        cell.font = { name: 'Times New Roman', size: 11, bold: true };
        cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2EFDA' } };
        cell.border = thinBorder;
    });

    let r2 = 4;
    let svGlobalIdx = 1;
    scheduledList.forEach(item => {
        const sLabel = SESSION_RULES[item.sessionCode]?.label || '';
        const svList = item.hd.students || [];
        svList.forEach((sv, sIdx) => {
            const svStart = item.startMins + sIdx * MINS_PER_SV;
            const svEnd = svStart + MINS_PER_SV;
            const slotStr = `${minsToHHMM(svStart)} - ${minsToHHMM(svEnd)}`;

            const row = ws2.getRow(r2);
            row.height = 24;
            const vals = [
                svGlobalIdx++,
                item.dateVN,
                sLabel,
                slotStr,
                item.place,
                item.hd.soHD,
                sv.maSV || '',
                sv.hoTenSV || '',
                sv.lop || ''
            ];

            vals.forEach((v, cIdx) => {
                const cell = row.getCell(cIdx + 1);
                cell.value = v;
                cell.font = { name: 'Times New Roman', size: 11 };
                cell.border = thinBorder;
                cell.alignment = {
                    horizontal: (cIdx === 4 || cIdx === 7) ? 'left' : 'center',
                    vertical: 'middle',
                    wrapText: true
                };
            });
            r2++;
        });
    });

    ws2.getColumn(1).width = 6;
    ws2.getColumn(2).width = 14;
    ws2.getColumn(3).width = 10;
    ws2.getColumn(4).width = 16;
    ws2.getColumn(5).width = 30;
    ws2.getColumn(6).width = 15;
    ws2.getColumn(7).width = 15;
    ws2.getColumn(8).width = 25;
    ws2.getColumn(9).width = 13;

    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    if (typeof saveAs === 'function') {
        saveAs(blob, 'Trinh_Tu_Bao_Cao_DATN.xlsx');
    } else {
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = 'Trinh_Tu_Bao_Cao_DATN.xlsx';
        a.click();
        URL.revokeObjectURL(url);
    }
}