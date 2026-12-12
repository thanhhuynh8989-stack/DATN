// js/hoidong-auto-scheduler.js
// Tác vụ độc lập: Xuất file Excel Trình tự bảo vệ tối ưu ít di chuyển nhất & giảm ca lẻ/thời gian chờ.
// - Tự động gắn vào menu xổ xuống "Xuất Hồ sơ & Thống kê" ngay dưới mục "Xuất DS Hội đồng".
// - Cho phép cấu hình Buổi chấm (Sáng / Chiều / Tối) riêng biệt cho từng Ngày bảo vệ.
// - Khung giờ chuẩn: Sáng 07:00 (<=8 SV), Chiều 13:00 (<=8 SV), Tối 17:30 (<=6 SV), Ngày <= 22 SV.
// - Thời lượng tối thiểu 30 phút/SV; giữ nguyên Ngày và Buổi đã có sẵn của Hội đồng.
// - Thuật toán 2 pha (Greedy + 2-Opt Local Search Swap) tối ưu di chuyển, gom buổi và triệt tiêu phút chờ.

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

function vnDateToISO(dateVN) {
    const p = normalizeDateVN(dateVN).split('/');
    if (p.length !== 3) return '';
    return `${p[2]}-${p[1].padStart(2, '0')}-${p[0].padStart(2, '0')}`;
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

function mergeRoomAndCampus(phong, diaDiem) {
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
 * Đọc dữ liệu chỉ-đọc (read-only) từ các box Hội đồng trên màn hình
 */
function readHoidongsSnapshotFromDOM() {
    const cards = Array.from(document.querySelectorAll('#workspace-hd .box-hoidong'));
    return cards.map((cardEl, idx) => {
        const titleEl = cardEl.querySelector('.hd-title');
        const soHD = (titleEl?.value || titleEl?.textContent || `Hội Đồng ${idx + 1}`).trim();

        const rawDate = cardEl.querySelector('.hd-date')?.value || '';
        const rawTime = cardEl.querySelector('.hd-time')?.value || '';
        const rawRoom = cardEl.querySelector('.hd-room')?.value || '';
        const rawLoc = cardEl.querySelector('.hd-location')?.value || '';

        const parsedTime = parseTimeRange(rawTime);
        const lockedDate = normalizeDateVN(rawDate);
        const lockedSession =
            (parsedTime ? detectSessionFromMinutes(parsedTime.startMins) : null) ||
            detectSessionFromText(rawTime) ||
            detectSessionFromText(soHD);

        const mergedPlace = mergeRoomAndCampus(rawRoom, rawLoc);

        const getRoleTeacher = (roleName) => {
            const card = cardEl.querySelector(`.dropzone-gv[data-role="${roleName}"] .card-item`);
            if (!card) return null;
            const id = (card.getAttribute('data-id') || '').trim();
            const name = (card.getAttribute('data-name') || '').trim();
            const donVi = (card.getAttribute('data-donvi') || 'Đại học Duy Tân').trim();
            const key = (id && !/^AUTO_GV_/i.test(id)) ? id.toUpperCase() : name.toUpperCase();
            return key ? { role: roleName, key, id, name, donVi } : null;
        };

        const ct = getRoleTeacher('Chủ tịch');
        const pb = getRoleTeacher('Phản biện');
        const tk = getRoleTeacher('Thư ký');
        const teachers = [ct, pb, tk].filter(Boolean);

        const students = Array.from(cardEl.querySelectorAll('.dropzone-sv .card-item')).map(svEl => ({
            maSV: (svEl.getAttribute('data-id') || '').trim(),
            hoTen: (svEl.getAttribute('data-name') || '').trim(),
            lop: (svEl.getAttribute('data-lop') || '').trim(),
            deTai: (svEl.getAttribute('data-detai') || '').trim(),
            gvhd: (svEl.getAttribute('data-gvhd') || '').trim(),
            nganh: (svEl.getAttribute('data-nganh') || '').trim()
        }));

        const svCount = students.length;
        return {
            index: idx,
            soHD,
            lockedDate,
            lockedSession,
            parsedTime,
            mergedPlace,
            ct,
            pb,
            tk,
            teachers,
            students,
            svCount,
            durationMins: Math.max(MINS_PER_STUDENT, svCount * MINS_PER_STUDENT)
        };
    });
}

/**
 * Hàm mục tiêu đa tiêu chí (càng thấp càng tối ưu):
 * - Trọng số 1 (1000đ): Mỗi lượt GV phải đổi phòng trong cùng ngày
 * - Trọng số 2 (100đ):  Mỗi buổi (Sáng/Chiều/Tối) mà 1 GV phải tham gia (giảm tình trạng đi chấm lẻ 1 ca/buổi)
 * - Trọng số 3 (1đ):    Mỗi phút GV phải ngồi chờ trống giữa 2 ca trong cùng 1 buổi
 */
function calculateGlobalScheduleCost(scheduleList) {
    let roomSwitches = 0;
    let activeTeacherSessions = 0;
    let totalIdleMins = 0;

    const byTeacherDay = new Map();
    scheduleList.forEach(item => {
        item.hd.teachers.forEach(t => {
            const key = `${t.key}__${item.dateVN}`;
            if (!byTeacherDay.has(key)) byTeacherDay.set(key, []);
            byTeacherDay.get(key).push(item);
        });
    });

    byTeacherDay.forEach(items => {
        items.sort((a, b) => a.startMins - b.startMins);

        for (let i = 1; i < items.length; i++) {
            if (items[i].place !== items[i - 1].place) {
                roomSwitches++;
            }
        }

        const bySession = new Map();
        items.forEach(it => {
            if (!bySession.has(it.sessionCode)) bySession.set(it.sessionCode, []);
            bySession.get(it.sessionCode).push(it);
        });

        activeTeacherSessions += bySession.size;

        bySession.forEach(sessItems => {
            sessItems.sort((a, b) => a.startMins - b.startMins);
            for (let i = 1; i < sessItems.length; i++) {
                const gap = sessItems[i].startMins - sessItems[i - 1].endMins;
                if (gap > 0) totalIdleMins += gap;
            }
        });
    });

    return roomSwitches * 1000 + activeTeacherSessions * 100 + totalIdleMins * 1;
}

/**
 * Kiểm tra tính hợp lệ toàn cục của lịch (định mức GV, không trùng giờ cá nhân, không trùng giờ phòng)
 */
function isValidFullSchedule(scheduleList) {
    const teacherDaySV = new Map();
    const teacherSessionSV = new Map();
    const teacherSlots = new Map();
    const roomSlots = new Map();

    const isOverlap = (s1, e1, s2, e2) => Math.max(s1, s2) < Math.min(e1, e2);

    for (const item of scheduleList) {
        const sCfg = SESSION_CONFIG[item.sessionCode];
        if (!sCfg) return false;

        if (!item.isPreFixed && (item.startMins < sCfg.startMins || item.endMins > sCfg.endMins)) {
            return false;
        }

        const rKey = `${item.dateVN}__${item.place}`;
        const existingRoom = roomSlots.get(rKey) || [];
        if (existingRoom.some(s => isOverlap(item.startMins, item.endMins, s.startMins, s.endMins))) {
            return false;
        }
        existingRoom.push({ startMins: item.startMins, endMins: item.endMins });
        roomSlots.set(rKey, existingRoom);

        for (const t of item.hd.teachers) {
            const tdKey = `${t.key}__${item.dateVN}`;
            const tsKey = `${t.key}__${item.dateVN}__${item.sessionCode}`;

            const newDaySV = (teacherDaySV.get(tdKey) || 0) + item.hd.svCount;
            const newSessSV = (teacherSessionSV.get(tsKey) || 0) + item.hd.svCount;
            if (newDaySV > MAX_SV_PER_DAY || newSessSV > sCfg.maxSV) return false;

            teacherDaySV.set(tdKey, newDaySV);
            teacherSessionSV.set(tsKey, newSessSV);

            const existingT = teacherSlots.get(tdKey) || [];
            if (existingT.some(s => isOverlap(item.startMins, item.endMins, s.startMins, s.endMins))) {
                return false;
            }
            existingT.push({ startMins: item.startMins, endMins: item.endMins });
            teacherSlots.set(tdKey, existingT);
        }
    }
    return true;
}

/**
 * Xếp lại giờ nối tiếp chuẩn 30p/SV trong từng cụm (Ngày + Buổi + Phòng) sau khi hoán đổi
 */
function reflowTimesInBuckets(scheduleList, recomputeTimeAndPlace) {
    const cloned = scheduleList.map(item => ({ ...item }));
    const buckets = new Map();

    cloned.forEach(item => {
        const key = `${item.dateVN}__${item.sessionCode}__${item.place}`;
        if (!buckets.has(key)) buckets.set(key, []);
        buckets.get(key).push(item);
    });

    buckets.forEach((items, key) => {
        const sCode = key.split('__')[1];
        const sCfg = SESSION_CONFIG[sCode];
        if (!sCfg) return;

        const fixed = items.filter(it => it.isPreFixed || (it.hd.parsedTime && !recomputeTimeAndPlace));
        const flex = items.filter(it => !fixed.includes(it));

        fixed.sort((a, b) => a.startMins - b.startMins);
        const occupied = fixed.map(f => ({ startMins: f.startMins, endMins: f.endMins }));

        flex.forEach(it => {
            let cursor = sCfg.startMins;
            occupied.sort((a, b) => a.startMins - b.startMins);
            for (const occ of occupied) {
                if (cursor + it.hd.durationMins <= occ.startMins) break;
                cursor = Math.max(cursor, occ.endMins);
            }
            it.startMins = cursor;
            it.endMins = cursor + it.hd.durationMins;
            occupied.push({ startMins: it.startMins, endMins: it.endMins });
        });
    });

    return cloned;
}

/**
 * Thuật toán lập lịch 2 pha:
 * - Pha 1: Xếp khởi tạo thông minh (ưu tiên giữ phòng & gom buổi)
 * - Pha 2: Local Search Swap (tự động thử hoán đổi cặp HĐ & đảo thứ tự trong buổi để giảm buổi lẻ & phút chờ)
 */
export function computeOptimalDefenseSequence({
    dateSessionRules = [],
    candidatePlaces = [],
    recomputeTimeAndPlace = false
} = {}) {
    const hoidongs = readHoidongsSnapshotFromDOM();
    if (hoidongs.length === 0) {
        return { ok: false, message: 'Chưa có Hội đồng nào trên khu vực làm việc để lập trình tự báo cáo!' };
    }

    const allowedSessionsByDate = new Map();
    dateSessionRules.forEach(rule => {
        const d = normalizeDateVN(rule.dateVN);
        if (!d) return;
        const validSess = (rule.sessions || []).filter(s => SESSION_CONFIG[s]);
        if (validSess.length === 0) return;
        if (!allowedSessionsByDate.has(d)) allowedSessionsByDate.set(d, new Set());
        validSess.forEach(s => allowedSessionsByDate.get(d).add(s));
    });

    hoidongs.forEach(hd => {
        if (hd.lockedDate && !allowedSessionsByDate.has(hd.lockedDate)) {
            allowedSessionsByDate.set(hd.lockedDate, new Set(['SANG', 'CHIEU', 'TOI']));
        }
    });

    const allDates = Array.from(allowedSessionsByDate.keys()).sort(
        (a, b) => dateSortKey(a).localeCompare(dateSortKey(b))
    );
    if (allDates.length === 0) {
        return { ok: false, message: 'Vui lòng chọn ít nhất 1 Ngày bảo vệ và tick chọn ít nhất 1 Buổi chấm!' };
    }

    const placeSet = new Set(candidatePlaces.map(s => s.trim()).filter(Boolean));
    hoidongs.forEach(hd => {
        if (hd.mergedPlace) placeSet.add(hd.mergedPlace);
    });
    const allPlaces = Array.from(placeSet);
    if (allPlaces.length === 0) {
        return { ok: false, message: 'Vui lòng nhập ít nhất 1 Địa điểm / Phòng thi!' };
    }

    const teacherFreq = new Map();
    hoidongs.forEach(hd => {
        hd.teachers.forEach(t => {
            teacherFreq.set(t.key, (teacherFreq.get(t.key) || 0) + 1);
        });
    });

    const fixedAssignments = [];
    const pendingHDs = [];

    hoidongs.forEach(hd => {
        const isFullyFixed = Boolean(
            hd.lockedDate &&
            hd.parsedTime &&
            hd.mergedPlace &&
            !recomputeTimeAndPlace
        );
        if (isFullyFixed) {
            const sCode = hd.lockedSession || detectSessionFromMinutes(hd.parsedTime.startMins) || 'SANG';
            const endMins = (hd.parsedTime.endMins && hd.parsedTime.endMins > hd.parsedTime.startMins)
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

    pendingHDs.sort((a, b) => {
        const lockA = (a.lockedDate ? 10 : 0) + (a.lockedSession ? 5 : 0) + (a.parsedTime ? 3 : 0);
        const lockB = (b.lockedDate ? 10 : 0) + (b.lockedSession ? 5 : 0) + (b.parsedTime ? 3 : 0);
        if (lockA !== lockB) return lockB - lockA;

        const freqA = a.teachers.reduce((sum, t) => sum + (teacherFreq.get(t.key) || 0), 0);
        const freqB = b.teachers.reduce((sum, t) => sum + (teacherFreq.get(t.key) || 0), 0);
        if (freqA !== freqB) return freqB - freqA;

        return b.svCount - a.svCount;
    });

    let scheduled = [...fixedAssignments];
    const unscheduled = [];
    const isOverlap = (s1, e1, s2, e2) => Math.max(s1, s2) < Math.min(e1, e2);

    // PHA 1: Xếp khởi tạo có xét thưởng gom buổi & nối tiếp liền mạch
    const evaluateCandidate = (hd, dateVN, sessionCode, place) => {
        const sCfg = SESSION_CONFIG[sessionCode];
        if (!sCfg) return null;

        for (const t of hd.teachers) {
            let svInSession = 0;
            let svInDay = 0;
            scheduled.forEach(item => {
                if (item.dateVN !== dateVN) return;
                if (!item.hd.teachers.some(x => x.key === t.key)) return;
                svInDay += item.hd.svCount;
                if (item.sessionCode === sessionCode) svInSession += item.hd.svCount;
            });
            if (svInSession + hd.svCount > sCfg.maxSV) return null;
            if (svInDay + hd.svCount > MAX_SV_PER_DAY) return null;
        }

        const roomBookings = scheduled
            .filter(item => item.dateVN === dateVN && item.sessionCode === sessionCode && item.place === place)
            .sort((a, b) => a.startMins - b.startMins);

        let chosenStart = null;
        let chosenEnd = null;

        if (hd.parsedTime && !recomputeTimeAndPlace) {
            const fixedStart = hd.parsedTime.startMins;
            const fixedEnd = (hd.parsedTime.endMins && hd.parsedTime.endMins > fixedStart)
                ? hd.parsedTime.endMins
                : fixedStart + hd.durationMins;
            if (roomBookings.some(b => isOverlap(fixedStart, fixedEnd, b.startMins, b.endMins))) return null;
            chosenStart = fixedStart;
            chosenEnd = fixedEnd;
        } else {
            let cursor = sCfg.startMins;
            for (const b of roomBookings) {
                if (cursor + hd.durationMins <= b.startMins) break;
                cursor = Math.max(cursor, b.endMins);
            }
            if (cursor + hd.durationMins > sCfg.endMins) return null;
            chosenStart = cursor;
            chosenEnd = cursor + hd.durationMins;
        }

        for (const t of hd.teachers) {
            const busy = scheduled.some(item =>
                item.dateVN === dateVN &&
                item.hd.teachers.some(x => x.key === t.key) &&
                isOverlap(chosenStart, chosenEnd, item.startMins, item.endMins)
            );
            if (busy) return null;
        }

        let penalty = 0;
        hd.teachers.forEach(t => {
            const sameDayItems = scheduled.filter(item =>
                item.dateVN === dateVN && item.hd.teachers.some(x => x.key === t.key)
            );
            const sameSessionItems = sameDayItems.filter(item => item.sessionCode === sessionCode);

            if (sameSessionItems.length > 0) {
                penalty -= 150;
                if (sameSessionItems.some(item => item.place === place)) penalty -= 100;
                if (sameSessionItems.some(item => item.endMins === chosenStart || item.startMins === chosenEnd)) {
                    penalty -= 40;
                }
            } else if (sameDayItems.length > 0) {
                penalty += sameDayItems.some(item => item.place === place) ? 20 : 80;
            } else {
                penalty += 50;
            }
        });

        penalty += allDates.indexOf(dateVN) * 4;
        penalty += sCfg.order * 2;
        if (roomBookings.length === 0) penalty += 10;

        return {
            hd,
            dateVN,
            sessionCode,
            startMins: chosenStart,
            endMins: chosenEnd,
            place,
            isPreFixed: false,
            _score: penalty
        };
    };

    pendingHDs.forEach(hd => {
        const allowedDates = hd.lockedDate ? [hd.lockedDate] : allDates;
        const allowedPlaces = (hd.mergedPlace && !recomputeTimeAndPlace) ? [hd.mergedPlace] : allPlaces;

        let bestPlan = null;
        for (const d of allowedDates) {
            const configuredSessionsForDay = Array.from(allowedSessionsByDate.get(d) || ['SANG', 'CHIEU', 'TOI']);
            const allowedSessions = hd.lockedSession ? [hd.lockedSession] : configuredSessionsForDay;

            for (const sCode of allowedSessions) {
                for (const p of allowedPlaces) {
                    const cand = evaluateCandidate(hd, d, sCode, p);
                    if (cand && (!bestPlan || cand._score < bestPlan._score)) {
                        bestPlan = cand;
                    }
                }
            }
        }

        if (bestPlan) scheduled.push(bestPlan);
        else unscheduled.push(hd);
    });

    // PHA 2: Tối ưu hóa hoán đổi cục bộ (2-Opt Local Search Swap)
    let improved = true;
    let guardIter = 0;
    while (improved && guardIter < 60) {
        improved = false;
        guardIter++;
        const currentCost = calculateGlobalScheduleCost(scheduled);

        for (let i = 0; i < scheduled.length; i++) {
            for (let j = i + 1; j < scheduled.length; j++) {
                const itemA = scheduled[i];
                const itemB = scheduled[j];

                if (itemA.isPreFixed || itemB.isPreFixed) continue;

                if (itemA.hd.lockedDate && itemA.hd.lockedDate !== itemB.dateVN) continue;
                if (itemB.hd.lockedDate && itemB.hd.lockedDate !== itemA.dateVN) continue;

                if (itemA.hd.lockedSession && itemA.hd.lockedSession !== itemB.sessionCode) continue;
                if (itemB.hd.lockedSession && itemB.hd.lockedSession !== itemA.sessionCode) continue;

                const allowedSessB = allowedSessionsByDate.get(itemB.dateVN);
                const allowedSessA = allowedSessionsByDate.get(itemA.dateVN);
                if (!itemA.hd.lockedSession && allowedSessB && !allowedSessB.has(itemB.sessionCode)) continue;
                if (!itemB.hd.lockedSession && allowedSessA && !allowedSessA.has(itemA.sessionCode)) continue;

                if (itemA.hd.mergedPlace && !recomputeTimeAndPlace && itemA.hd.mergedPlace !== itemB.place) continue;
                if (itemB.hd.mergedPlace && !recomputeTimeAndPlace && itemB.hd.mergedPlace !== itemA.place) continue;

                const candidateList = scheduled.map((it, idx) => {
                    if (idx === i) {
                        return { ...it, dateVN: itemB.dateVN, sessionCode: itemB.sessionCode, place: itemB.place };
                    }
                    if (idx === j) {
                        return { ...it, dateVN: itemA.dateVN, sessionCode: itemA.sessionCode, place: itemA.place };
                    }
                    return { ...it };
                });

                const temp = candidateList[i];
                candidateList[i] = candidateList[j];
                candidateList[j] = temp;

                const reflowed = reflowTimesInBuckets(candidateList, recomputeTimeAndPlace);
                if (!isValidFullSchedule(reflowed)) continue;

                const newCost = calculateGlobalScheduleCost(reflowed);
                if (newCost < currentCost) {
                    scheduled = reflowed;
                    improved = true;
                    break;
                }
            }
            if (improved) break;
        }
    }

    // Sắp xếp kết quả cuối cùng theo Ngày -> Buổi -> Địa điểm -> Giờ bắt đầu
    scheduled.sort((a, b) => {
        const dDiff = dateSortKey(a.dateVN).localeCompare(dateSortKey(b.dateVN));
        if (dDiff !== 0) return dDiff;
        const sDiff = SESSION_CONFIG[a.sessionCode].order - SESSION_CONFIG[b.sessionCode].order;
        if (sDiff !== 0) return sDiff;
        const pDiff = a.place.localeCompare(b.place, 'vi', { numeric: true });
        if (pDiff !== 0) return pDiff;
        return a.startMins - b.startMins;
    });

    // Thống kê di chuyển & định mức của từng Giảng viên
    const teacherStatsMap = new Map();
    scheduled.forEach(item => {
        item.hd.teachers.forEach(t => {
            if (!teacherStatsMap.has(t.key)) {
                teacherStatsMap.set(t.key, {
                    maGV: t.id,
                    hoTenGV: t.name,
                    donVi: t.donVi,
                    byDate: new Map()
                });
            }
            const rec = teacherStatsMap.get(t.key);
            if (!rec.byDate.has(item.dateVN)) {
                rec.byDate.set(item.dateVN, {
                    dateVN: item.dateVN,
                    sangSV: 0,
                    chieuSV: 0,
                    toiSV: 0,
                    slots: []
                });
            }
            const dRec = rec.byDate.get(item.dateVN);
            if (item.sessionCode === 'SANG') dRec.sangSV += item.hd.svCount;
            else if (item.sessionCode === 'CHIEU') dRec.chieuSV += item.hd.svCount;
            else if (item.sessionCode === 'TOI') dRec.toiSV += item.hd.svCount;

            dRec.slots.push({
                startMins: item.startMins,
                endMins: item.endMins,
                place: item.place,
                soHD: item.hd.soHD,
                role: t.role,
                svCount: item.hd.svCount
            });
        });
    });

    let totalStaySameRoom = 0;
    let totalSwitchRoom = 0;
    const teacherSummaryRows = [];

    teacherStatsMap.forEach(rec => {
        const sortedDates = Array.from(rec.byDate.values()).sort(
            (a, b) => dateSortKey(a.dateVN).localeCompare(dateSortKey(b.dateVN))
        );
        sortedDates.forEach(dRec => {
            dRec.slots.sort((a, b) => a.startMins - b.startMins);
            let daySwitches = 0;
            for (let i = 1; i < dRec.slots.length; i++) {
                if (dRec.slots[i].place === dRec.slots[i - 1].place) {
                    totalStaySameRoom++;
                } else {
                    totalSwitchRoom++;
                    daySwitches++;
                }
            }
            const timelineText = dRec.slots
                .map(s => `${minsToHHMM(s.startMins)}-${minsToHHMM(s.endMins)} [${s.place}] (${s.soHD} - ${s.role}, ${s.svCount} SV)`)
                .join('\n');

            teacherSummaryRows.push({
                maGV: /^AUTO_GV_/i.test(rec.maGV) ? '' : rec.maGV,
                hoTenGV: rec.hoTenGV,
                donVi: rec.donVi,
                dateVN: dRec.dateVN,
                sangSV: dRec.sangSV,
                chieuSV: dRec.chieuSV,
                toiSV: dRec.toiSV,
                tongSV: dRec.sangSV + dRec.chieuSV + dRec.toiSV,
                daySwitches,
                timelineText
            });
        });
    });

    teacherSummaryRows.sort((a, b) => {
        const dDiff = dateSortKey(a.dateVN).localeCompare(dateSortKey(b.dateVN));
        if (dDiff !== 0) return dDiff;
        return a.hoTenGV.localeCompare(b.hoTenGV, 'vi');
    });

    return {
        ok: true,
        totalHDs: hoidongs.length,
        scheduled,
        unscheduled,
        totalStaySameRoom,
        totalSwitchRoom,
        teacherSummaryRows
    };
}

/**
 * Xuất file Excel Trình tự bảo vệ tối ưu (độc lập hoàn toàn)
 */
export async function exportOptimalSequenceExcel(result) {
    if (typeof ExcelJS === 'undefined') {
        alert('Thiếu thư viện ExcelJS từ lib/exceljs.min.js!');
        return;
    }

    const workbook = new ExcelJS.Workbook();
    const thinBorder = {
        top: { style: 'thin' },
        left: { style: 'thin' },
        bottom: { style: 'thin' },
        right: { style: 'thin' }
    };
    const mediumBottomBorder = {
        top: { style: 'thin' },
        left: { style: 'thin' },
        bottom: { style: 'medium' },
        right: { style: 'thin' }
    };

    const admCfg = window.appAdminConfig || {};
    const uniName = (admCfg.universityName || 'ĐẠI HỌC DUY TÂN').toUpperCase();
    const schoolName = (admCfg.schoolName || 'TRƯỜNG CÔNG NGHỆ VÀ KỸ THUẬT').toUpperCase();

    // SHEET 1: TRÌNH TỰ BẢO VỆ ĐỒ ÁN TỐT NGHIỆP
    const ws1 = workbook.addWorksheet('Trinh_Tu_Bao_Ve', { views: [{ showGridLines: true }] });

    ws1.mergeCells('A1:D1');
    ws1.getCell('A1').value = `${uniName} — ${schoolName}`;
    ws1.getCell('A1').font = { name: 'Times New Roman', size: 11, bold: true };

    ws1.mergeCells('A2:K2');
    ws1.getCell('A2').value = 'TRÌNH TỰ BẢO VỆ ĐỒ ÁN TỐT NGHIỆP (TỐI ƯU LỊCH & ĐỊA ĐIỂM)';
    ws1.getCell('A2').font = { name: 'Times New Roman', size: 13, bold: true };
    ws1.getCell('A2').alignment = { horizontal: 'center', vertical: 'middle' };
    ws1.getRow(2).height = 26;

    ws1.mergeCells('A3:K3');
    ws1.getCell('A3').value = `Quy tắc: Sáng 07:00 (≤8 SV) • Chiều 13:00 (≤8 SV) • Tối 17:30 (≤6 SV) • Thời lượng tối thiểu 30 phút/SV • Giữ cố định vị trí thành viên HĐ`;
    ws1.getCell('A3').font = { name: 'Times New Roman', size: 10, italic: true };
    ws1.getCell('A3').alignment = { horizontal: 'center', vertical: 'middle' };

    const headers1 = [
        'STT', 'NGÀY BẢO VỆ', 'BUỔI', 'KHUNG GIỜ\nHỘI ĐỒNG', 'ĐỊA ĐIỂM\n(PHÒNG / CƠ SỞ)',
        'HỘI ĐỒNG', 'THÀNH VIÊN HỘI ĐỒNG\n(CT / PB / TK)', 'GIỜ DỰ KIẾN\nTỪNG SV',
        'MSSV', 'HỌ VÀ TÊN SINH VIÊN', 'LỚP / TÊN ĐỀ TÀI'
    ];
    ws1.getRow(5).height = 32;
    headers1.forEach((h, i) => {
        const cell = ws1.getCell(5, i + 1);
        cell.value = h;
        cell.font = { name: 'Times New Roman', size: 10, bold: true };
        cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9E1F2' } };
        cell.border = thinBorder;
    });

    let rIdx = 6;
    result.scheduled.forEach((item, groupIdx) => {
        const hd = item.hd;
        const svList = hd.students.length > 0
            ? hd.students
            : [{ maSV: '', hoTen: '(Chưa xếp sinh viên)', lop: '', deTai: '' }];
        const span = svList.length;
        const startR = rIdx;
        const endR = startR + span - 1;
        const zebraFill = (groupIdx % 2 === 1)
            ? { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } }
            : null;

        const hdTimeRange = `${minsToHHMM(item.startMins)} - ${minsToHHMM(item.endMins)}`;
        const sessionLabel = SESSION_CONFIG[item.sessionCode]?.label || '';
        const membersText = [
            hd.ct ? `CT: ${hd.ct.name}` : '',
            hd.pb ? `PB: ${hd.pb.name}` : '',
            hd.tk ? `TK: ${hd.tk.name}` : ''
        ].filter(Boolean).join('\n');

        svList.forEach((sv, sIdx) => {
            const currR = startR + sIdx;
            const isLast = (sIdx === span - 1);
            const svStart = item.startMins + sIdx * MINS_PER_STUDENT;
            const svEnd = svStart + MINS_PER_STUDENT;
            const svTimeStr = hd.students.length > 0 ? `${minsToHHMM(svStart)} - ${minsToHHMM(svEnd)}` : hdTimeRange;
            const topicText = [sv.lop ? `[${sv.lop}]` : '', sv.deTai].filter(Boolean).join(' ');

            ws1.getRow(currR).height = Math.max(24, Math.ceil((topicText.length || 20) / 38) * 15 + 6);

            ws1.getCell(`H${currR}`).value = svTimeStr;
            ws1.getCell(`I${currR}`).value = sv.maSV;
            ws1.getCell(`I${currR}`).numFmt = '@';
            ws1.getCell(`J${currR}`).value = sv.hoTen;
            ws1.getCell(`K${currR}`).value = topicText;

            for (let c = 1; c <= 11; c++) {
                const cell = ws1.getCell(currR, c);
                cell.font = { name: 'Times New Roman', size: 10 };
                cell.border = isLast ? mediumBottomBorder : thinBorder;
                if (zebraFill) cell.fill = zebraFill;
                if (c === 5 || c === 7 || c === 10 || c === 11) {
                    cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
                } else {
                    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
                }
            }
        });

        const mergeCols = [
            { col: 'A', val: groupIdx + 1, bold: true },
            { col: 'B', val: item.dateVN, bold: true },
            { col: 'C', val: sessionLabel, bold: false },
            { col: 'D', val: hdTimeRange, bold: true },
            { col: 'E', val: item.place, bold: true },
            { col: 'F', val: hd.soHD, bold: true },
            { col: 'G', val: membersText, bold: false }
        ];

        mergeCols.forEach(mc => {
            ws1.getCell(`${mc.col}${startR}`).value = mc.val;
            if (mc.bold) {
                ws1.getCell(`${mc.col}${startR}`).font = { name: 'Times New Roman', size: 10, bold: true };
            }
            if (endR > startR) {
                ws1.mergeCells(`${mc.col}${startR}:${mc.col}${endR}`);
            }
            ws1.getCell(`${mc.col}${endR}`).border = mediumBottomBorder;
        });

        rIdx += span;
    });

    if (result.unscheduled.length > 0) {
        rIdx += 1;
        ws1.mergeCells(`A${rIdx}:K${rIdx}`);
        const warnCell = ws1.getCell(`A${rIdx}`);
        warnCell.value = `⚠️ LƯU Ý: Còn ${result.unscheduled.length} Hội đồng chưa đủ quỹ phòng/ngày hoặc vượt định mức ca chấm: ${result.unscheduled.map(h => h.soHD).join(', ')}`;
        warnCell.font = { name: 'Times New Roman', size: 10, bold: true, color: { argb: 'FFC00000' } };
    }

    ws1.columns = [
        { width: 6 },
        { width: 14 },
        { width: 9 },
        { width: 15 },
        { width: 26 },
        { width: 15 },
        { width: 28 },
        { width: 14 },
        { width: 14 },
        { width: 23 },
        { width: 38 }
    ];

    // SHEET 2: THỐNG KÊ CA CHẤM & DI CHUYỂN CỦA GIẢNG VIÊN
    const ws2 = workbook.addWorksheet('Thong_Ke_Di_Chuyen_GV', { views: [{ showGridLines: true }] });
    ws2.mergeCells('A1:J1');
    ws2.getCell('A1').value = 'BẢNG TỔNG HỢP SỐ CA CHẤM & LƯỢT DI CHUYỂN PHÒNG CỦA GIẢNG VIÊN';
    ws2.getCell('A1').font = { name: 'Times New Roman', size: 12, bold: true };
    ws2.getCell('A1').alignment = { horizontal: 'center', vertical: 'middle' };
    ws2.getRow(1).height = 24;

    const headers2 = [
        'STT', 'MÃ GV', 'HỌ VÀ TÊN GIẢNG VIÊN', 'NGÀY CHẤM',
        'CA SÁNG\n(≤8)', 'CA CHIỀU\n(≤8)', 'CA TỐI\n(≤6)', 'TỔNG NGÀY\n(≤22)',
        'SỐ LƯỢT\nĐỔI PHÒNG', 'CHI TIẾT TRÌNH TỰ CHẤM TRONG NGÀY'
    ];
    ws2.getRow(3).height = 30;
    headers2.forEach((h, i) => {
        const c = ws2.getCell(3, i + 1);
        c.value = h;
        c.font = { name: 'Times New Roman', size: 10, bold: true };
        c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
        c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2EFDA' } };
        c.border = thinBorder;
    });

    result.teacherSummaryRows.forEach((row, idx) => {
        const r = 4 + idx;
        const lineCount = (row.timelineText.match(/\n/g) || []).length + 1;
        ws2.getRow(r).height = Math.max(24, lineCount * 15 + 6);

        ws2.getCell(`A${r}`).value = idx + 1;
        ws2.getCell(`B${r}`).value = row.maGV;
        ws2.getCell(`C${r}`).value = row.hoTenGV;
        ws2.getCell(`D${r}`).value = row.dateVN;
        ws2.getCell(`E${r}`).value = row.sangSV;
        ws2.getCell(`F${r}`).value = row.chieuSV;
        ws2.getCell(`G${r}`).value = row.toiSV;
        ws2.getCell(`H${r}`).value = row.tongSV;
        ws2.getCell(`I${r}`).value = row.daySwitches;
        ws2.getCell(`J${r}`).value = row.timelineText;

        for (let c = 1; c <= 10; c++) {
            const cell = ws2.getCell(r, c);
            cell.font = { name: 'Times New Roman', size: 10, bold: c === 8 || (c === 9 && row.daySwitches > 0) };
            cell.border = thinBorder;
            cell.alignment = {
                horizontal: (c === 3 || c === 10) ? 'left' : 'center',
                vertical: 'middle',
                wrapText: true
            };
        }
    });

    ws2.columns = [
        { width: 6 },
        { width: 12 },
        { width: 25 },
        { width: 13 },
        { width: 10 },
        { width: 10 },
        { width: 10 },
        { width: 11 },
        { width: 12 },
        { width: 52 }
    ];

    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    saveAs(blob, 'Trinh_Tu_Bao_Ve_Toi_Uu.xlsx');
}

/**
 * Tạo 1 dòng cấu hình Ngày + 3 checkbox Buổi (Sáng / Chiều / Tối) trong Modal
 */
function appendDateSessionRow(tbodyEl, dateVN = '', sessions = ['SANG', 'CHIEU', 'TOI']) {
    if (!tbodyEl) return;
    const isoVal = vnDateToISO(dateVN);
    const sSet = new Set(sessions);

    const tr = document.createElement('tr');
    tr.innerHTML = `
        <td>
            <input type="date" class="form-control form-control-sm seq-row-date" value="${escapeHtml(isoVal)}">
        </td>
        <td class="text-center align-middle">
            <input type="checkbox" class="form-check-input seq-chk-sang" ${sSet.has('SANG') ? 'checked' : ''}>
        </td>
        <td class="text-center align-middle">
            <input type="checkbox" class="form-check-input seq-chk-chieu" ${sSet.has('CHIEU') ? 'checked' : ''}>
        </td>
        <td class="text-center align-middle">
            <input type="checkbox" class="form-check-input seq-chk-toi" ${sSet.has('TOI') ? 'checked' : ''}>
        </td>
        <td class="text-center align-middle">
            <button type="button" class="btn btn-sm btn-outline-danger py-0 px-2 btn-remove-seq-date" title="Xóa ngày này">✕</button>
        </td>
    `;
    tr.querySelector('.btn-remove-seq-date')?.addEventListener('click', () => {
        tr.remove();
    });
    tbodyEl.appendChild(tr);
}

/**
 * Tìm đúng vị trí bên trong menu "Xuất Hồ sơ & Thống kê" (ngay dưới "Xuất DS Hội đồng")
 * và chèn mục "Xuất Trình tự Bảo vệ (Tối ưu)". Hỗ trợ cả trường hợp menu được nạp trễ (async).
 */
function injectMenuItemIntoExportDropdown(onClickHandler) {
    if (document.getElementById('btn-export-optimal-sequence')) return true;

    // 1. Tìm chính xác item "Xuất DS Hội đồng" hoặc "Xuất DS Phản biện" trong bất kỳ container menu nào
    const candidates = Array.from(document.querySelectorAll('.dropdown-menu a, .dropdown-menu button, .dropdown-item, [role="menu"] a, [role="menu"] button'));
    const refItem = candidates.find(el => {
        const txt = (el.textContent || '').trim();
        return /xuất\s*(ds|danh\s*sách)\s*hội\s*đồng/i.test(txt) || /xuất\s*(ds|danh\s*sách)\s*phản\s*biện/i.test(txt);
    });

    if (refItem) {
        const actionBtn = document.createElement(refItem.tagName === 'A' ? 'a' : 'button');
        if (actionBtn.tagName === 'BUTTON') actionBtn.type = 'button';
        else actionBtn.href = '#';

        actionBtn.id = 'btn-export-optimal-sequence';
        actionBtn.className = refItem.className || 'dropdown-item';
        actionBtn.innerHTML = '🪄 Xuất Trình tự Bảo vệ (Tối ưu)';
        actionBtn.title = 'Tác vụ độc lập: Cấu hình Ngày/Buổi chấm & xuất file Excel Trình tự bảo vệ tối ưu ít di chuyển nhất';
        actionBtn.addEventListener('click', onClickHandler);

        const parentLi = refItem.closest('li');
        if (parentLi && parentLi.parentElement) {
            const newLi = document.createElement('li');
            newLi.appendChild(actionBtn);
            parentLi.insertAdjacentElement('afterend', newLi);
        } else {
            refItem.insertAdjacentElement('afterend', actionBtn);
        }
        return true;
    }

    // 2. Nếu chưa thấy item con, tìm nút cha "Xuất Hồ sơ & Thống kê" để lấy .dropdown-menu đi kèm
    const toggleBtn = Array.from(document.querySelectorAll('button, a.btn')).find(btn =>
        /xuất\s*hồ\s*sơ/i.test((btn.textContent || '').trim())
    );
    if (toggleBtn) {
        const wrapper = toggleBtn.closest('.dropdown, .btn-group, .dropup') || toggleBtn.parentElement;
        const menuEl = wrapper?.querySelector('.dropdown-menu');
        if (menuEl) {
            const actionBtn = document.createElement('button');
            actionBtn.type = 'button';
            actionBtn.id = 'btn-export-optimal-sequence';
            actionBtn.className = 'dropdown-item fw-semibold text-primary';
            actionBtn.innerHTML = '🪄 Xuất Trình tự Bảo vệ (Tối ưu)';
            actionBtn.addEventListener('click', onClickHandler);

            if (menuEl.tagName === 'UL') {
                const li = document.createElement('li');
                li.appendChild(actionBtn);
                menuEl.appendChild(li);
            } else {
                menuEl.appendChild(actionBtn);
            }
            return true;
        }
    }

    return false;
}

/**
 * Khởi tạo mục chọn độc lập nằm bên trong menu "Xuất Hồ sơ & Thống kê"
 */
export function initHoidongAutoScheduler() {
    // Tạo Modal cấu hình Ngày - Buổi chấm từng ngày & Địa điểm
    if (!document.getElementById('modalOptimalSequence')) {
        const modalHtml = `
            <div class="modal fade" id="modalOptimalSequence" tabindex="-1" aria-hidden="true">
                <div class="modal-dialog modal-lg modal-dialog-scrollable">
                    <div class="modal-content">
                        <div class="modal-header bg-primary text-white py-2">
                            <h6 class="modal-title fw-bold mb-0">🪄 XUẤT TRÌNH TỰ BẢO VỆ TỐI ƯU (ÍT DI CHUYỂN NHẤT)</h6>
                            <button type="button" class="btn-close btn-close-white" data-bs-dismiss="modal" aria-label="Đóng"></button>
                        </div>
                        <div class="modal-body small">
                            <div class="alert alert-info py-2 px-3 mb-2">
                                <strong>Quy tắc khung giờ & định mức:</strong> Sáng <code>07:00</code> (≤8 SV) • Chiều <code>13:00</code> (≤8 SV) • Tối <code>17:30</code> (≤6 SV) • Tối thiểu <code>30 phút/SV</code>.
                                Các Hội đồng đã có sẵn <strong>Ngày</strong> và/hoặc <strong>Buổi</strong> sẽ được giữ nguyên.
                            </div>

                            <div class="row g-3">
                                <div class="col-md-7">
                                    <div class="d-flex justify-content-between align-items-center mb-1">
                                        <label class="form-label fw-bold mb-0">1. Cấu hình Ngày & Buổi chấm từng ngày:</label>
                                        <button type="button" id="btn-add-seq-date-row" class="btn btn-sm btn-outline-primary py-0 px-2" style="font-size: 12px;">
                                            + Thêm ngày
                                        </button>
                                    </div>
                                    <div class="table-responsive border rounded">
                                        <table class="table table-sm table-bordered mb-0 align-middle">
                                            <thead class="table-light text-center">
                                                <tr>
                                                    <th style="width: 38%;">Ngày bảo vệ</th>
                                                    <th>Sáng<br><span class="text-muted fw-normal" style="font-size:10px;">(07:00)</span></th>
                                                    <th>Chiều<br><span class="text-muted fw-normal" style="font-size:10px;">(13:00)</span></th>
                                                    <th>Tối<br><span class="text-muted fw-normal" style="font-size:10px;">(17:30)</span></th>
                                                    <th style="width: 40px;">Xóa</th>
                                                </tr>
                                            </thead>
                                            <tbody id="seq-date-session-tbody"></tbody>
                                        </table>
                                    </div>
                                    <div class="form-text" style="font-size: 11px;">* Ví dụ: Ngày 19/12 chỉ tick <strong>Chiều</strong>, ngày 20/12 tick cả <strong>Sáng, Chiều, Tối</strong>.</div>
                                </div>

                                <div class="col-md-5">
                                    <label class="form-label fw-bold mb-1">2. Danh sách Địa điểm / Phòng thi (gộp Phòng & Cơ sở):</label>
                                    <textarea id="seq-input-places" class="form-control form-control-sm" rows="5" placeholder="Mỗi địa điểm 1 dòng hoặc cách nhau dấu phẩy.&#10;VD:&#10;Phòng 301 - Cơ sở 254 NVL&#10;Phòng 302 - Cơ sở 254 NVL"></textarea>
                                    <div class="form-text" style="font-size: 11px;">* Tự lấy thêm các Địa điểm đã có sẵn trên Hội đồng.</div>
                                </div>
                            </div>

                            <div class="form-check mt-2 pt-2 border-top">
                                <input class="form-check-input" type="checkbox" id="seq-opt-recompute">
                                <label class="form-check-label" for="seq-opt-recompute">
                                    Tính lại Giờ & Địa điểm tối ưu cho cả các HĐ đã điền sẵn (vẫn khóa cứng <strong>Ngày</strong> và <strong>Buổi</strong>)
                                </label>
                            </div>
                            <div id="seq-preview-status" class="mt-2 d-none"></div>
                        </div>
                        <div class="modal-footer py-2">
                            <button type="button" class="btn btn-secondary btn-sm" data-bs-dismiss="modal">Đóng</button>
                            <button type="button" id="btn-run-export-sequence" class="btn btn-success btn-sm fw-bold">
                                📥 Tính tối ưu & Xuất Excel Trình tự
                            </button>
                        </div>
                    </div>
                </div>
            </div>
        `;
        document.body.insertAdjacentHTML('beforeend', modalHtml);
    }

    const modalEl = document.getElementById('modalOptimalSequence');
    const tbodyDates = document.getElementById('seq-date-session-tbody');
    const btnAddDateRow = document.getElementById('btn-add-seq-date-row');
    const inputPlaces = document.getElementById('seq-input-places');
    const chkRecompute = document.getElementById('seq-opt-recompute');
    const statusBox = document.getElementById('seq-preview-status');
    const btnRunExport = document.getElementById('btn-run-export-sequence');

    const openModalHandler = (e) => {
        e.preventDefault();
        const snapshot = readHoidongsSnapshotFromDOM();
        const foundDates = [...new Set(snapshot.map(h => h.lockedDate).filter(Boolean))].sort(
            (a, b) => dateSortKey(a).localeCompare(dateSortKey(b))
        );
        const foundPlaces = [...new Set(snapshot.map(h => h.mergedPlace).filter(Boolean))];

        if (tbodyDates && tbodyDates.children.length === 0) {
            if (foundDates.length > 0) {
                foundDates.forEach(dVN => {
                    const sessionsInDay = [...new Set(
                        snapshot.filter(h => h.lockedDate === dVN && h.lockedSession).map(h => h.lockedSession)
                    )];
                    appendDateSessionRow(
                        tbodyDates,
                        dVN,
                        sessionsInDay.length > 0 ? sessionsInDay : ['SANG', 'CHIEU', 'TOI']
                    );
                });
            } else {
                appendDateSessionRow(tbodyDates, '', ['SANG', 'CHIEU', 'TOI']);
            }
        }

        if (!inputPlaces.value.trim() && foundPlaces.length > 0) {
            inputPlaces.value = foundPlaces.join('\n');
        }
        statusBox.classList.add('d-none');

        if (modalEl && window.bootstrap) {
            bootstrap.Modal.getOrCreateInstance(modalEl).show();
        }
    };

    // Thử gắn ngay lập tức; nếu menu "Xuất Hồ sơ & Thống kê" được nạp động về sau thì dùng MutationObserver tự gắn ngay khi nó xuất hiện
    if (!injectMenuItemIntoExportDropdown(openModalHandler)) {
        const observer = new MutationObserver(() => {
            if (injectMenuItemIntoExportDropdown(openModalHandler)) {
                observer.disconnect();
            }
        });
        observer.observe(document.body, { childList: true, subtree: true });
    }

    btnAddDateRow?.addEventListener('click', () => {
        appendDateSessionRow(tbodyDates, '', ['SANG', 'CHIEU', 'TOI']);
    });

    btnRunExport?.addEventListener('click', async () => {
        const dateSessionRules = [];
        const rows = Array.from(tbodyDates?.querySelectorAll('tr') || []);
        rows.forEach(tr => {
            const rawIso = tr.querySelector('.seq-row-date')?.value || '';
            const dateVN = normalizeDateVN(rawIso);
            if (!dateVN) return;
            const sessions = [];
            if (tr.querySelector('.seq-chk-sang')?.checked) sessions.push('SANG');
            if (tr.querySelector('.seq-chk-chieu')?.checked) sessions.push('CHIEU');
            if (tr.querySelector('.seq-chk-toi')?.checked) sessions.push('TOI');
            if (sessions.length > 0) {
                dateSessionRules.push({ dateVN, sessions });
            }
        });

        const candidatePlaces = inputPlaces.value
            .split(/[\n,;]+/)
            .map(s => s.trim())
            .filter(Boolean);

        const res = computeOptimalDefenseSequence({
            dateSessionRules,
            candidatePlaces,
            recomputeTimeAndPlace: Boolean(chkRecompute?.checked)
        });

        statusBox.classList.remove('d-none');
        if (!res.ok) {
            statusBox.className = 'alert alert-danger py-2 px-3 mt-2 mb-0 small';
            statusBox.textContent = `❌ ${res.message}`;
            return;
        }

        const warnText = res.unscheduled.length > 0
            ? `<div class="text-danger fw-semibold mt-1">⚠️ Còn ${res.unscheduled.length} HĐ chưa đủ quỹ phòng/buổi hoặc vượt định mức GV: ${escapeHtml(res.unscheduled.map(h => h.soHD).join(', '))}</div>`
            : '';

        statusBox.className = `alert alert-${res.unscheduled.length > 0 ? 'warning' : 'success'} py-2 px-3 mt-2 mb-0 small`;
        statusBox.innerHTML = `
            <div class="fw-bold">✅ Đã xuất file <code>Trinh_Tu_Bao_Ve_Toi_Uu.xlsx</code> (${res.scheduled.length}/${res.totalHDs} Hội đồng)!</div>
            <div class="mt-1">• Số lượt GV ngồi cố định 1 phòng qua nhiều ca: <strong class="text-success">${res.totalStaySameRoom} lượt</strong> | Số lượt GV đổi phòng trong ngày: <strong>${res.totalSwitchRoom} lượt</strong></div>
            ${warnText}
        `;

        await exportOptimalSequenceExcel(res);
    });
}