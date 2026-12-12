// js/hoidong-auto-scheduler.js
// Module tự động sắp xếp Ngày, Buổi/Giờ và Địa điểm (Phòng + Cơ sở gộp) cho các Hội đồng bảo vệ ĐATN:
// - Khung giờ chuẩn: Sáng 07:00 (tối đa 8 SV), Chiều 13:00 (tối đa 8 SV), Tối 17:30 (tối đa 6 SV), Tổng ngày <= 22 SV.
// - Thời lượng mỗi SV: tối thiểu 30 phút (tự động cộng nối tiếp giờ bắt đầu trong cùng phòng/buổi).
// - Tuân thủ 100% Ngày và Buổi (hoặc Giờ cụ thể) đã có sẵn của Hội đồng.
// - Tối ưu giảm tối đa số lượt chuyển phòng của thành viên Hội đồng.

const SESSION_CONFIG = {
    SANG:  { code: 'SANG',  label: 'Sáng',  startMins: 7 * 60,       endMins: 11 * 60 + 30, maxSV: 8, order: 1 },
    CHIEU: { code: 'CHIEU', label: 'Chiều', startMins: 13 * 60,      endMins: 17 * 60 + 30, maxSV: 8, order: 2 },
    TOI:   { code: 'TOI',   label: 'Tối',   startMins: 17 * 60 + 30, endMins: 21 * 60,      maxSV: 6, order: 3 }
};

const MAX_SV_PER_DAY = 22;
const MINS_PER_STUDENT = 30;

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

function normalizeDateVN(rawDate) {
    const s = String(rawDate || '').trim();
    if (!s) return '';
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

function cleanPlacePlaceholder(val) {
    const s = String(val || '').trim();
    if (!s || /^--\s*chọn/i.test(s) || /^phòng\s*\(/i.test(s)) return '';
    return s;
}

/**
 * Gộp Phòng & Cơ sở thành 1 chuỗi địa điểm chuẩn nhất quán
 */
export function mergeRoomAndCampus(phong, diaDiem) {
    const p = cleanPlacePlaceholder(phong);
    const d = cleanPlacePlaceholder(diaDiem);
    if (p && d) {
        if (d.toLowerCase().includes(p.toLowerCase())) return d;
        if (p.toLowerCase().includes(d.toLowerCase())) return p;
        const pLabel = /^(phòng|p\.|p\s)/i.test(p) ? p : `Phòng ${p}`;
        return `${pLabel} - ${d}`;
    }
    if (p) return /^(phòng|p\.|p\s)/i.test(p) ? p : `Phòng ${p}`;
    return d;
}

/**
 * Đọc danh sách các thẻ Hội đồng hiện có trên DOM (#workspace-hd .box-hoidong)
 */
function readHoidongCardsFromDOM() {
    const cards = Array.from(document.querySelectorAll('#workspace-hd .box-hoidong'));
    return cards.map((cardEl, idx) => {
        const titleEl = cardEl.querySelector('.hd-title, .card-header input, .card-header strong, .card-header span');
        const soHD = (titleEl?.value || titleEl?.textContent || `Hội đồng ${idx + 1}`).trim();

        // Tìm input/select ngày, giờ, phòng, cơ sở linh hoạt theo class/name/placeholder/type
        const dateInput = cardEl.querySelector('input[type="date"], input[name*="ngay" i], input[class*="ngay" i], input[placeholder*="ngày" i]');
        const timeInput = cardEl.querySelector('input[type="time"], input[name*="gio" i], input[class*="gio" i], input[placeholder*="giờ" i]');
        const sessionSelect = cardEl.querySelector('select[name*="buoi" i], select[class*="buoi" i], input[name*="buoi" i], input[class*="buoi" i]');
        const roomInput = cardEl.querySelector('input[name*="phong" i], select[name*="phong" i], input[class*="phong" i], select[class*="phong" i], input[placeholder*="phòng" i]');
        const campusInput = cardEl.querySelector('input[name*="diadiem" i], select[name*="diadiem" i], input[name*="coso" i], select[name*="coso" i], input[class*="diadiem" i], select[class*="diadiem" i], input[placeholder*="cơ sở" i], input[placeholder*="địa điểm" i]');

        const rawDate = dateInput?.value || cardEl.getAttribute('data-ngay') || '';
        const rawTime = timeInput?.value || cardEl.getAttribute('data-gio') || '';
        const rawBuoi = sessionSelect?.value || cardEl.getAttribute('data-buoi') || '';
        const rawPhong = roomInput?.value || cardEl.getAttribute('data-phong') || '';
        const rawDiaDiem = campusInput?.value || cardEl.getAttribute('data-diadiem') || '';

        const parsedTime = parseTimeRange(rawTime);
        const lockedDate = normalizeDateVN(rawDate);
        const lockedSession =
            detectSessionFromText(rawBuoi) ||
            (parsedTime ? detectSessionFromMinutes(parsedTime.startMins) : null) ||
            detectSessionFromText(rawTime) ||
            detectSessionFromText(soHD);

        const mergedPlace = mergeRoomAndCampus(rawPhong, rawDiaDiem);

        // Lấy danh sách Giảng viên trong Hội đồng
        const gvCards = Array.from(cardEl.querySelectorAll('.dropzone-gv .card-item'));
        const teachers = gvCards.map(gvEl => {
            const id = (gvEl.getAttribute('data-id') || '').trim();
            const name = (gvEl.getAttribute('data-name') || gvEl.querySelector('.fw-bold')?.textContent || '').trim();
            const key = (id && !/^AUTO_GV_/i.test(id)) ? id.toUpperCase() : name.toUpperCase();
            return { key, id, name };
        }).filter(t => t.key);

        // Đếm số Sinh viên trong Hội đồng
        const svCards = Array.from(cardEl.querySelectorAll('.dropzone-sv .card-item'));
        const svCount = svCards.length;

        return {
            index: idx,
            cardEl,
            soHD,
            dateInput,
            timeInput,
            sessionSelect,
            roomInput,
            campusInput,
            rawDate,
            rawTime,
            rawBuoi,
            rawPhong,
            rawDiaDiem,
            lockedDate,
            lockedSession,
            parsedTime,
            mergedPlace,
            teachers,
            svCount,
            durationMins: Math.max(MINS_PER_STUDENT, svCount * MINS_PER_STUDENT)
        };
    });
}

/**
 * Ghi ngược kết quả Ngày, Giờ, Địa điểm (gộp Phòng + Cơ sở) lên DOM của thẻ Hội đồng
 */
function applyScheduleToDOMCard(hd, plan) {
    // 1. Cập nhật Ngày
    if (hd.dateInput) {
        if (hd.dateInput.type === 'date') {
            const p = plan.dateVN.split('/');
            if (p.length === 3) hd.dateInput.value = `${p[2]}-${p[1]}-${p[0]}`;
        } else {
            hd.dateInput.value = plan.dateVN;
        }
        hd.dateInput.dispatchEvent(new Event('change', { bubbles: true }));
    }
    hd.cardEl.setAttribute('data-ngay', plan.dateVN);

    // 2. Cập nhật Buổi (nếu thẻ HĐ có ô select/input buổi riêng)
    if (hd.sessionSelect) {
        const label = SESSION_CONFIG[plan.sessionCode]?.label || '';
        const opt = Array.from(hd.sessionSelect.options || []).find(o =>
            detectSessionFromText(o.value) === plan.sessionCode || detectSessionFromText(o.text) === plan.sessionCode
        );
        if (opt) {
            hd.sessionSelect.value = opt.value;
        } else {
            hd.sessionSelect.value = label;
        }
        hd.sessionSelect.dispatchEvent(new Event('change', { bubbles: true }));
    }
    hd.cardEl.setAttribute('data-buoi', SESSION_CONFIG[plan.sessionCode]?.label || '');

    // 3. Cập nhật Giờ (dạng HH:mm để tương thích cả input[type="time"] lẫn input[type="text"])
    const startHHMM = minsToHHMM(plan.startMins);
    const endHHMM = minsToHHMM(plan.endMins);
    if (hd.timeInput) {
        if (hd.timeInput.type === 'time') {
            hd.timeInput.value = startHHMM;
        } else {
            hd.timeInput.value = `${startHHMM} - ${endHHMM}`;
        }
        hd.timeInput.dispatchEvent(new Event('change', { bubbles: true }));
    }
    hd.cardEl.setAttribute('data-gio', `${startHHMM} - ${endHHMM}`);

    // 4. Cập nhật Địa điểm (gộp Phòng + Cơ sở)
    if (hd.roomInput && hd.campusInput) {
        // Tách nhẹ nếu người dùng nhập dạng "Phòng 301 - Cơ sở 254 NVL", nếu không thì đặt vào ô Phòng & xóa ô Cơ sở để không bị lặp
        const splitMatch = plan.place.match(/^(.*?)\s*[-–|]\s*(.+)$/);
        if (splitMatch && hd.campusInput.tagName === 'INPUT') {
            hd.roomInput.value = splitMatch[1].trim();
            hd.campusInput.value = splitMatch[2].trim();
        } else {
            hd.roomInput.value = plan.place;
            if (hd.campusInput.tagName === 'INPUT') hd.campusInput.value = '';
            else if (hd.campusInput.tagName === 'SELECT') hd.campusInput.selectedIndex = 0;
        }
        hd.roomInput.dispatchEvent(new Event('change', { bubbles: true }));
        hd.campusInput.dispatchEvent(new Event('change', { bubbles: true }));
    } else if (hd.roomInput) {
        hd.roomInput.value = plan.place;
        hd.roomInput.dispatchEvent(new Event('change', { bubbles: true }));
    } else if (hd.campusInput) {
        hd.campusInput.value = plan.place;
        hd.campusInput.dispatchEvent(new Event('change', { bubbles: true }));
    }
    hd.cardEl.setAttribute('data-phong', plan.place);
    hd.cardEl.setAttribute('data-diadiem', '');
}

/**
 * Thuật toán lõi: Lập lịch Hội đồng tối ưu số lượt di chuyển ít nhất
 */
export function runAutoScheduleHoidongs({
    candidateDates = [],
    candidatePlaces = [],
    overwriteExistingPlaceAndTime = false
} = {}) {
    const hoidongs = readHoidongCardsFromDOM();
    if (hoidongs.length === 0) {
        return { ok: false, message: 'Chưa có Hội đồng nào trên khu vực làm việc để sắp xếp!' };
    }

    // Hợp nhất danh sách Ngày từ cấu hình + các Ngày đã có sẵn trên thẻ Hội đồng
    const dateSet = new Set(candidateDates.map(normalizeDateVN).filter(Boolean));
    hoidongs.forEach(hd => {
        if (hd.lockedDate) dateSet.add(hd.lockedDate);
    });
    const allDates = Array.from(dateSet).sort((a, b) => dateSortKey(a).localeCompare(dateSortKey(b)));

    if (allDates.length === 0) {
        return { ok: false, message: 'Vui lòng nhập ít nhất 1 Ngày bảo vệ (VD: 19/12/2026)!' };
    }

    // Hợp nhất danh sách Địa điểm (Phòng + Cơ sở gộp)
    const placeSet = new Set(candidatePlaces.map(s => s.trim()).filter(Boolean));
    hoidongs.forEach(hd => {
        if (hd.mergedPlace) placeSet.add(hd.mergedPlace);
    });
    const allPlaces = Array.from(placeSet);
    if (allPlaces.length === 0) {
        return { ok: false, message: 'Vui lòng nhập ít nhất 1 Địa điểm / Phòng thi!' };
    }

    // Đếm tần suất tham gia Hội đồng của từng Giảng viên để xếp các HĐ "đầu mối" trước
    const teacherFreq = new Map();
    hoidongs.forEach(hd => {
        hd.teachers.forEach(t => {
            teacherFreq.set(t.key, (teacherFreq.get(t.key) || 0) + 1);
        });
    });

    // Phân loại: HĐ đã chốt cứng hoàn toàn vs HĐ cần xếp
    const fixedAssignments = [];
    const pendingHDs = [];

    hoidongs.forEach(hd => {
        const hasFullFixed = Boolean(
            hd.lockedDate &&
            hd.parsedTime &&
            hd.mergedPlace &&
            !overwriteExistingPlaceAndTime
        );
        if (hasFullFixed) {
            const sCode = hd.lockedSession || detectSessionFromMinutes(hd.parsedTime.startMins) || 'SANG';
            const endMins = hd.parsedTime.endMins && hd.parsedTime.endMins > hd.parsedTime.startMins
                ? hd.parsedTime.endMins
                : hd.parsedTime.startMins + hd.durationMins;
            fixedAssignments.push({
                hd,
                dateVN: hd.lockedDate,
                sessionCode: sCode,
                startMins: hd.parsedTime.startMins,
                endMins,
                place: hd.mergedPlace,
                isPreFixed: true
            });
        } else {
            pendingHDs.push(hd);
        }
    });

    // Sắp xếp thứ tự ưu tiên xếp lịch:
    // 1. HĐ đã có sẵn Ngày + Buổi/Giờ -> xếp trước để giữ chỗ
    // 2. HĐ đã có sẵn Ngày -> xếp nhì
    // 3. HĐ có tổng tần suất GV tham gia nhiều HĐ nhất -> xếp làm mỏ neo vị trí
    pendingHDs.sort((a, b) => {
        const scoreLockA = (a.lockedDate ? 10 : 0) + (a.lockedSession ? 5 : 0) + (a.parsedTime ? 3 : 0);
        const scoreLockB = (b.lockedDate ? 10 : 0) + (b.lockedSession ? 5 : 0) + (b.parsedTime ? 3 : 0);
        if (scoreLockA !== scoreLockB) return scoreLockB - scoreLockA;

        const freqA = a.teachers.reduce((sum, t) => sum + (teacherFreq.get(t.key) || 0), 0);
        const freqB = b.teachers.reduce((sum, t) => sum + (teacherFreq.get(t.key) || 0), 0);
        if (freqA !== freqB) return freqB - freqA;

        return b.svCount - a.svCount;
    });

    // Trạng thái lịch đã xếp
    const scheduled = [...fixedAssignments];
    const unscheduled = [];

    const isOverlap = (s1, e1, s2, e2) => Math.max(s1, s2) < Math.min(e1, e2);

    // Kiểm tra tính hợp lệ & tính điểm phạt di chuyển cho ứng viên (dateVN, sessionCode, place)
    const evaluateCandidate = (hd, dateVN, sessionCode, place) => {
        const sCfg = SESSION_CONFIG[sessionCode];
        if (!sCfg) return null;

        // 1. Kiểm tra định mức số SV của từng Giảng viên trong Buổi và trong Ngày
        for (const t of hd.teachers) {
            let svInSession = 0;
            let svInDay = 0;
            scheduled.forEach(item => {
                if (item.dateVN !== dateVN) return;
                if (!item.hd.teachers.some(x => x.key === t.key)) return;
                svInDay += item.hd.svCount;
                if (item.sessionCode === sessionCode) {
                    svInSession += item.hd.svCount;
                }
            });
            if (svInSession + hd.svCount > sCfg.maxSV) return null;
            if (svInDay + hd.svCount > MAX_SV_PER_DAY) return null;
        }

        // 2. Xác định khung giờ bắt đầu & kết thúc tại (dateVN, sessionCode, place)
        const roomBookings = scheduled
            .filter(item => item.dateVN === dateVN && item.sessionCode === sessionCode && item.place === place)
            .sort((a, b) => a.startMins - b.startMins);

        let chosenStart = null;
        let chosenEnd = null;

        // Nếu HĐ đã có sẵn giờ cụ thể (và người dùng không chọn ghi đè giờ)
        if (hd.parsedTime && !overwriteExistingPlaceAndTime) {
            const fixedStart = hd.parsedTime.startMins;
            const fixedEnd = (hd.parsedTime.endMins && hd.parsedTime.endMins > fixedStart)
                ? hd.parsedTime.endMins
                : fixedStart + hd.durationMins;

            // Kiểm tra phòng có trống vào khung giờ cố định này không
            const roomBusy = roomBookings.some(b => isOverlap(fixedStart, fixedEnd, b.startMins, b.endMins));
            if (roomBusy) return null;

            chosenStart = fixedStart;
            chosenEnd = fixedEnd;
        } else {
            // Tìm khoảng trống sớm nhất trong phòng của buổi này (mỗi SV ít nhất 30 phút)
            let cursor = sCfg.startMins;
            for (const b of roomBookings) {
                if (cursor + hd.durationMins <= b.startMins) {
                    break;
                }
                cursor = Math.max(cursor, b.endMins);
            }
            if (cursor + hd.durationMins > sCfg.endMins) {
                return null; // Hết quỹ thời gian của buổi tại phòng này
            }
            chosenStart = cursor;
            chosenEnd = cursor + hd.durationMins;
        }

        // 3. Kiểm tra trùng giờ của từng thành viên HĐ tại các phòng khác trong cùng ngày
        for (const t of hd.teachers) {
            const teacherBusy = scheduled.some(item =>
                item.dateVN === dateVN &&
                item.hd.teachers.some(x => x.key === t.key) &&
                isOverlap(chosenStart, chosenEnd, item.startMins, item.endMins)
            );
            if (teacherBusy) return null;
        }

        // 4. Tính điểm tối ưu di chuyển (Penalty càng thấp càng tốt):
        let penalty = 0;
        let sameRoomMatches = 0;
        let sameDayMatches = 0;

        hd.teachers.forEach(t => {
            const sameDayItems = scheduled.filter(item =>
                item.dateVN === dateVN && item.hd.teachers.some(x => x.key === t.key)
            );
            if (sameDayItems.length > 0) {
                sameDayMatches++;
                // Thưởng cực lớn nếu giảng viên đã ngồi sẵn ở đúng phòng này trong ngày -> 0 lượt di chuyển!
                if (sameDayItems.some(item => item.place === place)) {
                    sameRoomMatches++;
                    penalty -= 120;
                } else {
                    // Cùng ngày nhưng khác phòng (liền kề) -> vẫn tốt hơn đi ngày khác
                    penalty -= 35;
                }
            } else {
                // Phải mở thêm một ngày đi chấm mới cho giảng viên này
                penalty += 25;
            }
        });

        // Ưu tiên lấp đầy các ngày/buổi đầu trước để lịch gọn
        penalty += allDates.indexOf(dateVN) * 4;
        penalty += sCfg.order * 2;
        // Ưu tiên dùng phòng đang mở sẵn trong buổi đó thay vì mở quá nhiều phòng mới
        if (roomBookings.length === 0) penalty += 8;

        return {
            hd,
            dateVN,
            sessionCode,
            startMins: chosenStart,
            endMins: chosenEnd,
            place,
            penalty,
            sameRoomMatches,
            sameDayMatches,
            isPreFixed: false
        };
    };

    // Chạy vòng lặp tìm phương án tối ưu cho từng Hội đồng cần xếp
    pendingHDs.forEach(hd => {
        const allowedDates = hd.lockedDate ? [hd.lockedDate] : allDates;
        const allowedSessions = hd.lockedSession ? [hd.lockedSession] : ['SANG', 'CHIEU', 'TOI'];
        const allowedPlaces = (hd.mergedPlace && !overwriteExistingPlaceAndTime)
            ? [hd.mergedPlace]
            : allPlaces;

        let bestPlan = null;

        for (const d of allowedDates) {
            for (const sCode of allowedSessions) {
                for (const p of allowedPlaces) {
                    const candidate = evaluateCandidate(hd, d, sCode, p);
                    if (!candidate) continue;
                    if (!bestPlan || candidate.penalty < bestPlan.penalty) {
                        bestPlan = candidate;
                    }
                }
            }
        }

        if (bestPlan) {
            scheduled.push(bestPlan);
        } else {
            unscheduled.push(hd);
        }
    });

    // Áp dụng kết quả lên giao diện
    let updatedCount = 0;
    scheduled.forEach(plan => {
        if (!plan.isPreFixed) {
            applyScheduleToDOMCard(plan.hd, plan);
            updatedCount++;
        }
    });

    // Thống kê số lượt di chuyển phòng của toàn bộ Giảng viên
    const teacherDailyPlaces = new Map(); // "teacherKey|date" -> Array<{ startMins, place, soHD, name }>
    scheduled.forEach(item => {
        item.hd.teachers.forEach(t => {
            const k = `${t.key}__${item.dateVN}`;
            if (!teacherDailyPlaces.has(k)) teacherDailyPlaces.set(k, []);
            teacherDailyPlaces.get(k).push({
                startMins: item.startMins,
                place: item.place,
                soHD: item.hd.soHD,
                name: t.name,
                dateVN: item.dateVN
            });
        });
    });

    let roomSwitchCount = 0;
    let staySameRoomCount = 0;
    const switchLogs = [];

    teacherDailyPlaces.forEach(entries => {
        if (entries.length < 2) return;
        entries.sort((a, b) => a.startMins - b.startMins);
        for (let i = 1; i < entries.length; i++) {
            if (entries[i].place === entries[i - 1].place) {
                staySameRoomCount++;
            } else {
                roomSwitchCount++;
                switchLogs.push(
                    `• ${entries[i].name} (${entries[i].dateVN}): ${entries[i - 1].place} (${entries[i - 1].soHD}) → ${entries[i].place} (${entries[i].soHD})`
                );
            }
        }
    });

    return {
        ok: true,
        totalHDs: hoidongs.length,
        updatedCount,
        fixedCount: fixedAssignments.length,
        unscheduled,
        staySameRoomCount,
        roomSwitchCount,
        switchLogs
    };
}

/**
 * Khởi tạo nút bấm & hộp thoại cấu hình nhanh trên giao diện
 */
export function initHoidongAutoScheduler() {
    const workspace = document.getElementById('workspace-hd');
    if (!workspace) return;

    // Tránh gắn trùng nút nếu gọi init nhiều lần
    if (document.getElementById('btn-open-auto-scheduler')) return;

    // Tạo thanh công cụ nhỏ ngay phía trên #workspace-hd
    const barHtml = `
        <div id="auto-scheduler-toolbar" class="d-flex flex-wrap align-items-center justify-content-between gap-2 p-2 mb-2 bg-light border rounded">
            <div class="small text-muted">
                <strong>Xếp lịch thông minh:</strong> Sáng <code>07:00</code> (≤8 SV) • Chiều <code>13:00</code> (≤8 SV) • Tối <code>17:30</code> (≤6 SV) • Tối thiểu <code>30p/SV</code>
            </div>
            <button type="button" id="btn-open-auto-scheduler" class="btn btn-sm btn-primary fw-semibold">
                🪄 Tự động xếp Ngày / Giờ / Địa điểm
            </button>
        </div>
        <div id="auto-scheduler-panel" class="card border-primary shadow-sm mb-3 d-none">
            <div class="card-header bg-primary text-white py-2 d-flex justify-content-between align-items-center">
                <span class="fw-bold small">🪄 CẤU HÌNH XẾP LỊCH HỘI ĐỒNG (TỐI ƯU ÍT DI CHUYỂN NHẤT)</span>
                <button type="button" id="btn-close-auto-scheduler" class="btn-close btn-close-white btn-sm" aria-label="Close"></button>
            </div>
            <div class="card-body py-2 px-3 small">
                <div class="row g-2">
                    <div class="col-md-6">
                        <label class="form-label fw-bold mb-1">1. Danh sách Ngày bảo vệ (cách nhau dấu phẩy hoặc xuống dòng):</label>
                        <textarea id="sched-input-dates" class="form-control form-control-sm" rows="2" placeholder="VD: 19/12/2026, 20/12/2026"></textarea>
                        <div class="form-text" style="font-size: 11px;">* Tự động giữ nguyên Ngày & Buổi của các Hội đồng đã nhập sẵn.</div>
                    </div>
                    <div class="col-md-6">
                        <label class="form-label fw-bold mb-1">2. Danh sách Địa điểm / Phòng thi (gộp Phòng & Cơ sở):</label>
                        <textarea id="sched-input-places" class="form-control form-control-sm" rows="2" placeholder="VD: Phòng 301 - Cơ sở 254 NVL, Phòng 302 - Cơ sở 254 NVL"></textarea>
                        <div class="form-text" style="font-size: 11px;">* Các phòng liền kề nhau; thuật toán ưu tiên giữ GV ngồi cố định 1 phòng.</div>
                    </div>
                </div>
                <div class="d-flex flex-wrap align-items-center justify-content-between gap-2 mt-2 pt-2 border-top">
                    <div class="form-check mb-0">
                        <input class="form-check-input" type="checkbox" id="sched-opt-overwrite">
                        <label class="form-check-label" for="sched-opt-overwrite">
                            Tính lại Giờ & Địa điểm cho các HĐ đã có sẵn (vẫn khóa cứng <strong>Ngày</strong> và <strong>Buổi</strong>)
                        </label>
                    </div>
                    <button type="button" id="btn-run-auto-scheduler" class="btn btn-sm btn-success fw-bold px-3">
                        ▶ Chạy xếp lịch tối ưu
                    </button>
                </div>
                <div id="auto-scheduler-result" class="mt-2 d-none"></div>
            </div>
        </div>
    `;

    workspace.insertAdjacentHTML('beforebegin', barHtml);

    const btnOpen = document.getElementById('btn-open-auto-scheduler');
    const btnClose = document.getElementById('btn-close-auto-scheduler');
    const panel = document.getElementById('auto-scheduler-panel');
    const inputDates = document.getElementById('sched-input-dates');
    const inputPlaces = document.getElementById('sched-input-places');
    const chkOverwrite = document.getElementById('sched-opt-overwrite');
    const btnRun = document.getElementById('btn-run-auto-scheduler');
    const resultBox = document.getElementById('auto-scheduler-result');

    btnOpen?.addEventListener('click', () => {
        panel.classList.toggle('d-none');
        if (!panel.classList.contains('d-none')) {
            // Tự động điền gợi ý từ các Ngày & Địa điểm đang có trên giao diện
            const existingHDs = readHoidongCardsFromDOM();
            const foundDates = [...new Set(existingHDs.map(h => h.lockedDate).filter(Boolean))];
            const foundPlaces = [...new Set(existingHDs.map(h => h.mergedPlace).filter(Boolean))];

            if (!inputDates.value.trim() && foundDates.length > 0) {
                inputDates.value = foundDates.join(', ');
            }
            if (!inputPlaces.value.trim() && foundPlaces.length > 0) {
                inputPlaces.value = foundPlaces.join(', ');
            }
        }
    });

    btnClose?.addEventListener('click', () => {
        panel.classList.add('d-none');
    });

    btnRun?.addEventListener('click', () => {
        const candidateDates = inputDates.value
            .split(/[\n,;]+/)
            .map(s => s.trim())
            .filter(Boolean);
        const candidatePlaces = inputPlaces.value
            .split(/[\n,;]+/)
            .map(s => s.trim())
            .filter(Boolean);

        const res = runAutoScheduleHoidongs({
            candidateDates,
            candidatePlaces,
            overwriteExistingPlaceAndTime: Boolean(chkOverwrite?.checked)
        });

        resultBox.classList.remove('d-none');
        if (!res.ok) {
            resultBox.className = 'alert alert-danger py-2 px-3 mt-2 mb-0 small';
            resultBox.textContent = `❌ ${res.message}`;
            return;
        }

        const hasUnscheduled = res.unscheduled.length > 0;
        resultBox.className = `alert alert-${hasUnscheduled ? 'warning' : 'success'} py-2 px-3 mt-2 mb-0 small`;

        const unscheduledHtml = hasUnscheduled
            ? `<div class="mt-1 text-danger fw-semibold">⚠️ Còn ${res.unscheduled.length} Hội đồng chưa đủ quỹ phòng/ngày hoặc vượt định mức ca của GV: ${escapeHtml(res.unscheduled.map(h => h.soHD).join(', '))}. Hãy bổ sung thêm Ngày hoặc Phòng!</div>`
            : '';

        const switchDetailHtml = res.switchLogs.length > 0
            ? `<div class="mt-1 pt-1 border-top text-muted" style="max-height: 110px; overflow-y: auto; white-space: pre-line;"><strong>Chi tiết lượt đổi phòng liền kề:</strong>\n${escapeHtml(res.switchLogs.join('\n'))}</div>`
            : '';

        resultBox.innerHTML = `
            <div class="fw-bold">
                ✅ Hoàn tất xếp lịch: Đã cập nhật ${res.updatedCount}/${res.totalHDs} Hội đồng (Giữ nguyên ${res.fixedCount} HĐ đã chốt).
            </div>
            <div class="mt-1">
                • Số lượt GV ngồi cố định tại 1 phòng qua nhiều ca: <strong class="text-success">${res.staySameRoomCount} lượt</strong> |
                Số lượt GV phải đổi phòng trong ngày: <strong class="${res.roomSwitchCount > 0 ? 'text-warning-emphasis' : 'text-success'}">${res.roomSwitchCount} lượt</strong>
            </div>
            ${unscheduledHtml}
            ${switchDetailHtml}
        `;
    });
}