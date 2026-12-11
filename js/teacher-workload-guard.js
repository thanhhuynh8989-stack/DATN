// js/teacher-workload-guard.js
// Module độc lập kiểm tra định mức số ca (số SV) chấm của từng Giảng viên theo Buổi và theo Ngày:
// - Buổi Sáng (< 12:00): tối đa 8 ca
// - Buổi Chiều (12:00 - 17:29): tối đa 8 ca
// - Buổi Tối (>= 17:30): tối đa 6 ca
// - Chưa có giờ cụ thể / Tổng cả ngày: tối đa 22 ca/ngày
// Hiển thị chính xác vị trí dòng SV trong file Excel upload để giáo vụ tra cứu nhanh.

export const WORKLOAD_LIMITS = {
    SANG: 8,
    CHIEU: 8,
    TOI: 6,
    NGAY: 22
};

function escapeHtml(str) {
    return String(str ?? '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
}

function parseStartMinutes(rawTime) {
    const str = String(rawTime || '').trim();
    if (!str || str === '--:--') return null;
    const firstPart = str.split(/[-–]/)[0].trim();
    const m = firstPart.match(/(\d{1,2})\s*[:hH]\s*(\d{1,2})?/);
    if (!m) return null;
    const hh = parseInt(m[1], 10);
    const mm = parseInt(m[2] || '0', 10);
    if (isNaN(hh) || isNaN(mm) || hh < 0 || hh > 23 || mm < 0 || mm > 59) return null;
    return hh * 60 + mm;
}

function classifyPeriod(gioStr) {
    const mins = parseStartMinutes(gioStr);
    if (mins === null) return 'UNSCHEDULED';
    if (mins < 12 * 60) return 'SANG';
    if (mins < (17 * 60 + 30)) return 'CHIEU'; // 12:00 -> 17:29
    return 'TOI';                              // >= 17:30
}

function getPeriodDisplayName(code) {
    if (code === 'SANG') return 'Buổi Sáng';
    if (code === 'CHIEU') return 'Buổi Chiều';
    if (code === 'TOI') return 'Buổi Tối';
    return 'Cả ngày (Chưa xếp giờ)';
}

function parseVNDateSortValue(dateStr) {
    const p = String(dateStr || '').split('/');
    if (p.length !== 3) return Number.MAX_SAFE_INTEGER;
    return new Date(Number(p[2]), Number(p[1]) - 1, Number(p[0])).getTime();
}

function createEmptyBucket() {
    return {
        count: 0,
        svKeys: new Set(),
        details: [],
        rowEntries: [] // Array<{ rowNum: number|null, maSV: string, hoTenSV: string, soHD: string, role: string, gioBV: string }>
    };
}

/**
 * Phân tích tải chấm của từng Giảng viên từ danh sách slots/hội đồng đã đọc
 */
export function evaluateTeacherWorkloadFromSlots(slots = []) {
    const teacherMap = new Map();

    const ensureTeacherDateStat = (gvObj, ngayKey) => {
        const tKey = String(gvObj.maGV || gvObj.hoTenGV || '').trim().toUpperCase();
        if (!teacherMap.has(tKey)) {
            teacherMap.set(tKey, {
                maGV: gvObj.maGV || '',
                hoTenGV: gvObj.hoTenGV || '',
                donVi: gvObj.donVi || '',
                dates: new Map()
            });
        }
        const tRec = teacherMap.get(tKey);
        if (gvObj.hoTenGV && gvObj.hoTenGV.length > tRec.hoTenGV.length) {
            tRec.hoTenGV = gvObj.hoTenGV;
        }

        if (!tRec.dates.has(ngayKey)) {
            tRec.dates.set(ngayKey, {
                ngayBV: ngayKey,
                SANG: createEmptyBucket(),
                CHIEU: createEmptyBucket(),
                TOI: createEmptyBucket(),
                UNSCHEDULED: createEmptyBucket(),
                TOTAL_DAY: createEmptyBucket()
            });
        }
        return tRec.dates.get(ngayKey);
    };

    slots.forEach(slot => {
        const ngayKey = String(slot.ngayBV || '').trim() || 'Chưa xác định ngày';
        const members = [
            slot.ct ? { ...slot.ct, role: 'Chủ tịch' } : null,
            slot.pb ? { ...slot.pb, role: 'Phản biện' } : null,
            slot.tk ? { ...slot.tk, role: 'Thư ký' } : null
        ].filter(Boolean);

        const svList = Array.isArray(slot.sinhViens) ? slot.sinhViens : [];
        if (members.length === 0 || svList.length === 0) return;

        svList.forEach((sv, idx) => {
            const svUnique = String(sv.maSV || `${slot.soHD}_${idx}`).trim().toUpperCase();
            const effectiveGio = String(sv.gioBV || slot.gioBV || '').trim();
            const periodCode = classifyPeriod(effectiveGio);
            const excelRowNum = Number.isFinite(Number(sv.excelRowNum)) ? Number(sv.excelRowNum) : null;

            members.forEach(m => {
                const dateStat = ensureTeacherDateStat(m, ngayKey);
                const bucket = dateStat[periodCode];
                const dayBucket = dateStat.TOTAL_DAY;

                const detailLabel = `HĐ ${slot.soHD} (${m.role}${effectiveGio ? ` - ${effectiveGio}` : ''})`;
                const entryObj = {
                    rowNum: excelRowNum,
                    maSV: sv.maSV || '',
                    hoTenSV: sv.hoTenSV || sv.hoTen || '',
                    soHD: slot.soHD,
                    role: m.role,
                    gioBV: effectiveGio
                };

                if (!bucket.svKeys.has(svUnique)) {
                    bucket.svKeys.add(svUnique);
                    bucket.count++;
                    bucket.rowEntries.push(entryObj);
                    if (!bucket.details.includes(detailLabel)) {
                        bucket.details.push(detailLabel);
                    }
                }

                if (!dayBucket.svKeys.has(svUnique)) {
                    dayBucket.svKeys.add(svUnique);
                    dayBucket.count++;
                    dayBucket.rowEntries.push(entryObj);
                    if (!dayBucket.details.includes(detailLabel)) {
                        dayBucket.details.push(detailLabel);
                    }
                }
            });
        });
    });

    const violations = [];
    const allTeacherStats = [];

    const sortRowEntries = (entries) => {
        return [...entries].sort((a, b) => {
            const ra = a.rowNum ?? Number.MAX_SAFE_INTEGER;
            const rb = b.rowNum ?? Number.MAX_SAFE_INTEGER;
            return ra - rb;
        });
    };

    teacherMap.forEach(tRec => {
        const sortedDates = Array.from(tRec.dates.values()).sort(
            (a, b) => parseVNDateSortValue(a.ngayBV) - parseVNDateSortValue(b.ngayBV)
        );

        sortedDates.forEach(dStat => {
            allTeacherStats.push({
                maGV: tRec.maGV,
                hoTenGV: tRec.hoTenGV,
                ngayBV: dStat.ngayBV,
                sang: dStat.SANG.count,
                chieu: dStat.CHIEU.count,
                toi: dStat.TOI.count,
                unscheduled: dStat.UNSCHEDULED.count,
                tongNgay: dStat.TOTAL_DAY.count
            });

            // 1. Buổi Sáng (> 8 ca)
            if (dStat.SANG.count > WORKLOAD_LIMITS.SANG) {
                violations.push({
                    maGV: tRec.maGV,
                    hoTenGV: tRec.hoTenGV,
                    ngayBV: dStat.ngayBV,
                    periodCode: 'SANG',
                    periodLabel: getPeriodDisplayName('SANG'),
                    actualCount: dStat.SANG.count,
                    maxLimit: WORKLOAD_LIMITS.SANG,
                    details: dStat.SANG.details,
                    rowEntries: sortRowEntries(dStat.SANG.rowEntries)
                });
            }

            // 2. Buổi Chiều (> 8 ca)
            if (dStat.CHIEU.count > WORKLOAD_LIMITS.CHIEU) {
                violations.push({
                    maGV: tRec.maGV,
                    hoTenGV: tRec.hoTenGV,
                    ngayBV: dStat.ngayBV,
                    periodCode: 'CHIEU',
                    periodLabel: getPeriodDisplayName('CHIEU'),
                    actualCount: dStat.CHIEU.count,
                    maxLimit: WORKLOAD_LIMITS.CHIEU,
                    details: dStat.CHIEU.details,
                    rowEntries: sortRowEntries(dStat.CHIEU.rowEntries)
                });
            }

            // 3. Buổi Tối (> 6 ca)
            if (dStat.TOI.count > WORKLOAD_LIMITS.TOI) {
                violations.push({
                    maGV: tRec.maGV,
                    hoTenGV: tRec.hoTenGV,
                    ngayBV: dStat.ngayBV,
                    periodCode: 'TOI',
                    periodLabel: getPeriodDisplayName('TOI'),
                    actualCount: dStat.TOI.count,
                    maxLimit: WORKLOAD_LIMITS.TOI,
                    details: dStat.TOI.details,
                    rowEntries: sortRowEntries(dStat.TOI.rowEntries)
                });
            }

            // 4. Chưa điền giờ cụ thể (> 22 ca/ngày) hoặc Tổng cả ngày (> 22 ca/ngày)
            if (dStat.UNSCHEDULED.count > WORKLOAD_LIMITS.NGAY) {
                violations.push({
                    maGV: tRec.maGV,
                    hoTenGV: tRec.hoTenGV,
                    ngayBV: dStat.ngayBV,
                    periodCode: 'UNSCHEDULED',
                    periodLabel: 'Cả ngày (Chưa điền giờ)',
                    actualCount: dStat.UNSCHEDULED.count,
                    maxLimit: WORKLOAD_LIMITS.NGAY,
                    details: dStat.UNSCHEDULED.details,
                    rowEntries: sortRowEntries(dStat.UNSCHEDULED.rowEntries)
                });
            } else if (dStat.TOTAL_DAY.count > WORKLOAD_LIMITS.NGAY) {
                violations.push({
                    maGV: tRec.maGV,
                    hoTenGV: tRec.hoTenGV,
                    ngayBV: dStat.ngayBV,
                    periodCode: 'TOTAL_DAY',
                    periodLabel: `Tổng cả ngày (Sáng ${dStat.SANG.count} + Chiều ${dStat.CHIEU.count} + Tối ${dStat.TOI.count})`,
                    actualCount: dStat.TOTAL_DAY.count,
                    maxLimit: WORKLOAD_LIMITS.NGAY,
                    details: dStat.TOTAL_DAY.details,
                    rowEntries: sortRowEntries(dStat.TOTAL_DAY.rowEntries)
                });
            }
        });
    });

    violations.sort((a, b) => {
        const dDiff = parseVNDateSortValue(a.ngayBV) - parseVNDateSortValue(b.ngayBV);
        if (dDiff !== 0) return dDiff;
        return a.hoTenGV.localeCompare(b.hoTenGV, 'vi');
    });

    return { violations, allTeacherStats };
}

/**
 * Định dạng danh sách dòng SV trong file Excel cho từng vi phạm,
 * đánh dấu đỏ các dòng bắt đầu vượt ngưỡng định mức (từ vị trí maxLimit + 1 trở đi)
 */
function formatExcelRowBadgesHtml(rowEntries = [], maxLimit = 8) {
    if (!Array.isArray(rowEntries) || rowEntries.length === 0) {
        return '<span class="text-muted fst-italic">Không xác định</span>';
    }

    const validNums = rowEntries
        .map(e => e.rowNum)
        .filter(n => Number.isFinite(n));
    const quickLineSummary = validNums.length > 0
        ? `<div class="fw-semibold text-dark mb-1">Dòng Excel: <span class="font-monospace">${validNums.join(', ')}</span></div>`
        : '';

    const tagsHtml = rowEntries.map((item, idx) => {
        const isOverflow = idx >= maxLimit;
        const rowLabel = Number.isFinite(item.rowNum) ? `Dòng ${item.rowNum}` : `SV #${idx + 1}`;
        const svInfo = item.maSV ? ` (${item.maSV})` : '';
        const titleTip = `${rowLabel} - ${item.hoTenSV} (${item.maSV}) | HĐ ${item.soHD} - ${item.role}${item.gioBV ? ` lúc ${item.gioBV}` : ''}`;

        if (isOverflow) {
            return `<span class="badge bg-danger text-white me-1 mb-1 font-monospace" title="${escapeHtml(titleTip)}">⚠️ ${escapeHtml(rowLabel)}${escapeHtml(svInfo)}</span>`;
        }
        return `<span class="badge bg-light text-secondary border me-1 mb-1 font-monospace" title="${escapeHtml(titleTip)}">${escapeHtml(rowLabel)}${escapeHtml(svInfo)}</span>`;
    }).join('');

    return `${quickLineSummary}<div class="d-flex flex-wrap">${tagsHtml}</div>`;
}

/**
 * Render hộp cảnh báo màu đỏ trực tiếp trên giao diện (ngay dưới thanh trạng thái nạp file)
 */
export function renderTeacherWorkloadAlertUI(violations = [], anchorElement = null) {
    const EXISTING_ID = 'teacher-workload-danger-box';
    const prevBox = document.getElementById(EXISTING_ID);
    if (prevBox) prevBox.remove();

    if (!Array.isArray(violations) || violations.length === 0) return;

    const anchor = anchorElement || document.getElementById('combined-import-status') || document.getElementById('workspace-hd');
    if (!anchor) return;

    const rowsHtml = violations.map((v, idx) => {
        const isTempId = !v.maGV || /^AUTO_GV_/i.test(v.maGV);
        const maDisplay = isTempId ? '' : ` <span class="badge bg-light text-dark border font-monospace">${escapeHtml(v.maGV)}</span>`;
        const overCount = v.actualCount - v.maxLimit;
        const excelRowsCellHtml = formatExcelRowBadgesHtml(v.rowEntries, v.maxLimit);

        return `
            <tr>
                <td class="text-center fw-semibold">${idx + 1}</td>
                <td class="fw-bold text-dark">${escapeHtml(v.hoTenGV)}${maDisplay}</td>
                <td class="text-nowrap">${escapeHtml(v.ngayBV)}</td>
                <td><span class="badge bg-danger-subtle text-danger border border-danger-subtle">${escapeHtml(v.periodLabel)}</span></td>
                <td class="text-center text-nowrap">
                    <span class="badge bg-danger fs-6">${v.actualCount} / ${v.maxLimit} ca</span>
                    <div class="text-danger fw-bold" style="font-size: 0.72rem;">(Vượt +${overCount} ca)</div>
                </td>
                <td>${excelRowsCellHtml}</td>
                <td class="small text-muted">${escapeHtml(v.details.join(' ; '))}</td>
            </tr>
        `;
    }).join('');

    const alertHtml = `
        <div id="${EXISTING_ID}" class="alert alert-danger border-danger shadow-sm py-2 px-3 mt-2 mb-2" role="alert">
            <div class="d-flex justify-content-between align-items-center gap-2 flex-wrap">
                <div class="fw-bold text-danger">
                    🚨 CẢNH BÁO ĐỎ VƯỢT ĐỊNH MỨC CA CHẤM: Phát hiện ${violations.length} lượt Giảng viên vượt giới hạn số SV/buổi (Sáng/Chiều ≤ 8 ca, Tối ≤ 6 ca, Chưa xếp giờ/Ngày ≤ 22 ca)
                </div>
                <button type="button" id="btn-toggle-workload-alert"
                        class="btn btn-sm btn-danger py-0 px-2 fw-semibold"
                        style="font-size: 12px; white-space: nowrap;">
                    Thu gọn ▲
                </button>
            </div>
            <div class="small text-danger-emphasis mt-1">
                * Các nhãn màu đỏ <span class="badge bg-danger font-monospace">⚠️ Dòng ...</span> đánh dấu những dòng SV bắt đầu vượt định mức trong file Excel upload (rê chuột vào từng thẻ để xem họ tên SV & giờ chấm).
            </div>
            <div id="teacher-workload-details" class="table-responsive mt-2 bg-white rounded border border-danger-subtle" style="max-height: 280px; overflow-y: auto;">
                <table class="table table-sm table-hover table-bordered align-middle mb-0 small">
                    <thead class="table-danger sticky-top">
                        <tr>
                            <th class="text-center" style="width: 42px;">STT</th>
                            <th>Giảng viên</th>
                            <th>Ngày chấm</th>
                            <th>Buổi / Khung tính</th>
                            <th class="text-center">Số ca / Định mức</th>
                            <th style="min-width: 240px;">Vị trí dòng SV trong file Excel</th>
                            <th>Chi tiết Hội đồng & Vai trò</th>
                        </tr>
                    </thead>
                    <tbody>
                        ${rowsHtml}
                    </tbody>
                </table>
            </div>
        </div>
    `;

    anchor.insertAdjacentHTML('afterend', alertHtml);

    const toggleBtn = document.getElementById('btn-toggle-workload-alert');
    const detailsEl = document.getElementById('teacher-workload-details');
    if (toggleBtn && detailsEl) {
        toggleBtn.addEventListener('click', () => {
            const isHidden = detailsEl.classList.contains('d-none');
            if (isHidden) {
                detailsEl.classList.remove('d-none');
                toggleBtn.textContent = 'Thu gọn ▲';
            } else {
                detailsEl.classList.add('d-none');
                toggleBtn.textContent = `Xem danh sách (${violations.length}) ▼`;
            }
        });
    }
}
